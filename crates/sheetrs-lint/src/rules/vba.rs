//! The checks of `PerfectXL` about the VBA code of the workbook, over the code that the model reads (a module whose
//! code was not read counts as empty).

use sheetrs_core::{MacroKind, Workbook};

use crate::{Config, Rule, RuleId, Scope, Severity, Violation};

/// The lines of code of a procedure from which `perfectxl/long-sub-or-function` reports a weakness, and from which a
/// risk.
const LONG_WEAKNESS: usize = 50;
const LONG_RISK: usize = 80;
/// The shares and lengths of `perfectxl/non-modular-code-base`: a module with more than this share of the lines of
/// code of the project, with at least this many lines.
const MODULE_SHARE: f64 = 0.9;
const MODULE_LINES: usize = 100;

/// The names of the procedures that VBA runs on an event of the workbook or of a sheet, in lower case, and the
/// prefixes of the ones that sheets and workbooks name by their object.
const EVENT_PREFIXES: &[&str] = &["workbook_", "worksheet_", "chart_", "app_"];
const EVENT_NAMES: &[&str] = &["auto_open", "auto_close"];

/// The five checks of `PerfectXL` over VBA, each its own rule: `perfectxl/recorded-macro` (a risk),
/// `perfectxl/auto-run-macro` (a risk), `perfectxl/long-sub-or-function` (a weakness over 50 lines of code and a risk
/// over 80), `perfectxl/non-modular-code-base` (a risk) and `perfectxl/missing-error-handling` (an observation).
/// A module of Basic that `LibreOffice` keeps is not VBA and is not read.
pub struct VbaCode;

impl Rule for VbaCode {
    fn id(&self) -> RuleId {
        "perfectxl/recorded-macro"
    }

    fn ids(&self) -> Vec<RuleId> {
        vec![
            "perfectxl/recorded-macro",
            "perfectxl/auto-run-macro",
            "perfectxl/long-sub-or-function",
            "perfectxl/non-modular-code-base",
            "perfectxl/missing-error-handling",
        ]
    }

    fn check(&mut self, workbook: &Workbook, _: &Config, found: &mut Vec<Violation>) {
        let modules: Vec<(&str, &str)> = workbook
            .macro_modules()
            .iter()
            .enumerate()
            .filter(|(_, module)| module.kind == MacroKind::Vba)
            .filter_map(|(index, module)| {
                Some((module.name.as_str(), workbook.macro_stored_code(index)?))
            })
            .collect();
        if modules.is_empty() {
            return;
        }
        let mut lines_by_module = Vec::new();
        let mut any_error_handling = false;
        for (name, code) in &modules {
            let (lines, handled) = read_module(name, code, found);
            any_error_handling |= handled;
            lines_by_module.push((*name, lines));
        }
        let total: usize = lines_by_module.iter().map(|(_, lines)| lines).sum();
        if let Some((name, lines)) = lines_by_module
            .iter()
            .max_by_key(|(_, lines)| *lines)
            .filter(|(_, lines)| {
                *lines >= MODULE_LINES
                    && f64::from(u32::try_from(*lines).unwrap_or(u32::MAX))
                        > MODULE_SHARE * f64::from(u32::try_from(total).unwrap_or(u32::MAX))
            })
        {
            report(
                found,
                "perfectxl/non-modular-code-base",
                Severity::Risk,
                &format!("Module {name} holds {lines} of the {total} lines of VBA code."),
            );
        }
        if !any_error_handling {
            report(
                found,
                "perfectxl/missing-error-handling",
                Severity::Observation,
                "No VBA statement begins with On Error.",
            );
        }
    }
}

/// Reads the code of a module: reports what its procedures break and gives its lines of code and whether any
/// statement begins with `On Error`.
fn read_module(name: &str, code: &str, found: &mut Vec<Violation>) -> (usize, bool) {
    let mut any_error_handling = false;
    let mut lines = 0;
    let mut procedure: Option<(String, usize)> = None;
    let mut recorded = false;
    let mut previous_comment = false;
    for line in code.lines() {
        let trimmed = line.trim();
        let lower = trimmed.to_ascii_lowercase();
        if trimmed.is_empty() {
            continue;
        }
        if trimmed.starts_with('\'') {
            // The comment that the recorder writes before the code it records.
            if lower.contains("macro recorded") || lower.contains("macro grabada") {
                recorded = true;
            }
            previous_comment = true;
            continue;
        }
        lines += 1;
        if lower.starts_with("on error") {
            any_error_handling = true;
        }
        if let Some(name_of) = procedure_start(&lower) {
            if previous_comment && recorded {
                report(
                    found,
                    "perfectxl/recorded-macro",
                    Severity::Risk,
                    &format!("Recorded macro in module {name}: {name_of}"),
                );
                recorded = false;
            }
            if is_event(name_of) {
                report(
                    found,
                    "perfectxl/auto-run-macro",
                    Severity::Risk,
                    &format!("Procedure {name_of} in module {name} runs by itself on an event."),
                );
            }
            procedure = Some((name_of.to_owned(), 0));
        }
        if let Some((_, length)) = procedure.as_mut() {
            *length += 1;
        }
        if is_procedure_end(&lower)
            && let Some((procedure_name, length)) = procedure.take()
        {
            let severity = if length > LONG_RISK {
                Some(Severity::Risk)
            } else if length > LONG_WEAKNESS {
                Some(Severity::Weakness)
            } else {
                None
            };
            if let Some(severity) = severity {
                report(
                    found,
                    "perfectxl/long-sub-or-function",
                    severity,
                    &format!("{procedure_name} in module {name} has {length} lines of code."),
                );
            }
        }
        previous_comment = false;
    }
    (lines, any_error_handling)
}

fn report(found: &mut Vec<Violation>, rule: RuleId, severity: Severity, message: &str) {
    found.push(Violation {
        rule,
        scope: Scope::Book,
        severity,
        message: message.to_owned(),
    });
}

/// The name of the procedure that a line (in lower case) starts, if it starts one.
fn procedure_start(line: &str) -> Option<&str> {
    let mut words = line.split_whitespace().peekable();
    while matches!(
        words.peek(),
        Some(&("public" | "private" | "friend" | "static"))
    ) {
        words.next();
    }
    match words.next()? {
        "sub" | "function" => {
            let name = words.next()?;
            Some(name.split('(').next().unwrap_or(name))
        }
        _ => None,
    }
}

fn is_procedure_end(line: &str) -> bool {
    matches!(line, "end sub" | "end function")
}

fn is_event(name: &str) -> bool {
    EVENT_NAMES.contains(&name) || EVENT_PREFIXES.iter().any(|prefix| name.starts_with(prefix))
}

#[cfg(test)]
mod tests {
    use sheetrs_core::{MacroModule, Workbook};

    use super::*;
    use crate::Linter;

    fn found(modules: &[(&str, String)]) -> Vec<(RuleId, Severity)> {
        let mut workbook = Workbook::new();
        workbook.sheet_builder("Data").finish();
        for (name, code) in modules {
            workbook.add_macro_module_with_code(
                MacroModule {
                    kind: MacroKind::Vba,
                    library: "VBAProject".to_owned(),
                    name: (*name).to_owned(),
                },
                code.clone(),
            );
        }
        Linter::default()
            .lint(&workbook)
            .violations()
            .iter()
            .filter(|violation| {
                violation.rule.starts_with("perfectxl/")
                    && violation.scope == Scope::Book
                    && violation.rule != "perfectxl/date-1904-system-enabled"
                    && !violation.rule.contains("calculation")
                    && !violation.rule.contains("external")
                    && !violation.rule.contains("file")
                    && !violation.rule.contains("old-")
            })
            .map(|violation| (violation.rule, violation.severity))
            .collect()
    }

    fn body(lines: usize) -> String {
        "x = 1\n".repeat(lines)
    }

    #[test]
    fn a_workbook_without_vba_reports_nothing() {
        assert_eq!(found(&[]), []);
    }

    #[test]
    fn a_recorded_macro_an_event_and_no_error_handling_are_reported() {
        let code = "' Macro1 Macro\n' Macro recorded 12/3/2021 by Ana\nSub Macro1()\nx = 1\nEnd Sub\nPrivate Sub Workbook_Open()\nx = 2\nEnd Sub\n";
        let result = found(&[("Module1", code.to_owned())]);
        assert_eq!(
            result,
            [
                ("perfectxl/recorded-macro", Severity::Risk),
                ("perfectxl/auto-run-macro", Severity::Risk),
                ("perfectxl/missing-error-handling", Severity::Observation),
            ]
        );
    }

    fn procedure(lines: usize) -> String {
        format!("Sub Work()\nOn Error Resume Next\n{}End Sub\n", body(lines))
    }

    #[test]
    fn a_procedure_of_47_lines_is_not_reported() {
        assert_eq!(found(&[("A", procedure(47))]), []);
    }

    #[test]
    fn a_procedure_of_49_lines_is_a_weakness() {
        assert_eq!(
            found(&[("A", procedure(49))]),
            [("perfectxl/long-sub-or-function", Severity::Weakness)]
        );
    }

    #[test]
    fn a_procedure_of_79_lines_is_a_risk() {
        assert_eq!(
            found(&[("A", procedure(79))]),
            [("perfectxl/long-sub-or-function", Severity::Risk)]
        );
    }

    #[test]
    fn one_module_with_most_of_the_code_is_not_modular() {
        let big = format!("Sub A()\nOn Error GoTo 0\n{}End Sub\n", body(120));
        let small = "Sub B()\nx = 1\nEnd Sub\n".to_owned();
        let result = found(&[("Module1", big), ("Module2", small)]);
        assert!(result.contains(&("perfectxl/non-modular-code-base", Severity::Risk)));
    }

    #[test]
    fn the_module_with_most_of_the_code_has_a_long_procedure() {
        let big = format!("Sub A()\nOn Error GoTo 0\n{}End Sub\n", body(120));
        let small = "Sub B()\nx = 1\nEnd Sub\n".to_owned();
        let result = found(&[("Module1", big), ("Module2", small)]);
        assert!(result.contains(&("perfectxl/long-sub-or-function", Severity::Risk)));
    }
}
