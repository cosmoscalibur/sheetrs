//! The report of a run as a reader takes it: text for a person, JSON for a program and SARIF 2.1.0 for the tools
//! that collect the findings of analysers.

use std::fmt::Write;

use serde_json::{Value, json};
use sheetrs_core::Workbook;

use crate::groups::text;
use crate::{Report, RuleId, Scope, Severity, Violation};

/// A format of the report.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Format {
    /// Text for a person, by sheet and rule.
    Text,
    /// A JSON list of the findings.
    Json,
    /// A SARIF 2.1.0 log.
    Sarif,
}

impl Format {
    /// The format of a name: `text`, `json` or `sarif`.
    #[must_use]
    pub fn of_name(name: &str) -> Option<Self> {
        match name {
            "text" => Some(Self::Text),
            "json" => Some(Self::Json),
            "sarif" => Some(Self::Sarif),
            _ => None,
        }
    }
}

/// Where a finding is: the sheet, by name, and the cells.
struct Place {
    kind: &'static str,
    sheet: Option<String>,
    cells: Option<String>,
}

fn place(scope: Scope, sheets: &[String]) -> Place {
    let name = |index: usize| sheets.get(index).cloned();
    match scope {
        Scope::Book => Place {
            kind: "workbook",
            sheet: None,
            cells: None,
        },
        Scope::Sheet(sheet) => Place {
            kind: "sheet",
            sheet: name(sheet),
            cells: None,
        },
        Scope::Cell(sheet, pos) => Place {
            kind: "cell",
            sheet: name(sheet),
            cells: Some(text(pos, pos)),
        },
        Scope::Range(sheet, first, last) => Place {
            kind: "range",
            sheet: name(sheet),
            cells: Some(text(first, last)),
        },
    }
}

fn sheet_names(workbook: &Workbook) -> Vec<String> {
    workbook
        .sheets()
        .map(|view| view.name().to_owned())
        .collect()
}

/// The report as text: the findings of the workbook and then those of each sheet in the order of the workbook,
/// each group by rule in the order of the report, each finding with its severity, its cells and its message, and
/// a last line with the counts of each severity.
#[must_use]
pub fn write_text(report: &Report, workbook: &Workbook) -> String {
    let sheets = sheet_names(workbook);
    let group = |violation: &Violation| match violation.scope {
        Scope::Book => None,
        Scope::Sheet(sheet) | Scope::Cell(sheet, _) | Scope::Range(sheet, _, _) => Some(sheet),
    };
    let mut groups: Vec<Option<usize>> = report.violations().iter().map(group).collect();
    groups.sort_unstable();
    groups.dedup();
    let mut out = String::new();
    for current in groups {
        let own: Vec<&Violation> = report
            .violations()
            .iter()
            .filter(|violation| group(violation) == current)
            .collect();
        match current {
            None => out.push_str("workbook\n"),
            Some(sheet) => {
                out.push_str("sheet ");
                out.push_str(sheets.get(sheet).map_or("?", String::as_str));
                out.push('\n');
            }
        }
        let mut rules: Vec<RuleId> = Vec::new();
        for violation in &own {
            if !rules.contains(&violation.rule) {
                rules.push(violation.rule);
            }
        }
        for rule in rules {
            out.push_str("  ");
            out.push_str(rule);
            out.push('\n');
            for violation in own.iter().filter(|violation| violation.rule == rule) {
                let cells = place(violation.scope, &sheets).cells;
                let _ = writeln!(
                    out,
                    "    {:<11} {}{}",
                    violation.severity.name(),
                    cells.map_or_else(String::new, |cells| format!("{cells}  ")),
                    violation.message
                );
            }
        }
    }
    let counts: Vec<String> = Severity::ALL
        .iter()
        .map(|severity| format!("{} {}", report.count(*severity), severity.name()))
        .collect();
    let _ = writeln!(
        out,
        "{} findings: {}",
        report.violations().len(),
        counts.join(", ")
    );
    out
}

/// The report as a JSON list, one object for each finding in the order of the report, with the keys `rule`,
/// `severity`, `scope` (`workbook`, `sheet`, `cell` or `range`), `sheet` (its name, or `null` for the workbook),
/// `range` (the cells, or `null` for the workbook and a sheet) and `message`.
#[must_use]
pub fn write_json(report: &Report, workbook: &Workbook) -> String {
    let sheets = sheet_names(workbook);
    let findings: Vec<Value> = report
        .violations()
        .iter()
        .map(|violation| {
            let place = place(violation.scope, &sheets);
            json!({
                "rule": violation.rule,
                "severity": violation.severity.name(),
                "scope": place.kind,
                "sheet": place.sheet,
                "range": place.cells,
                "message": violation.message,
            })
        })
        .collect();
    let mut out = format!("{:#}", Value::Array(findings));
    out.push('\n');
    out
}

/// The level of SARIF of a severity.
fn level(severity: Severity) -> &'static str {
    match severity {
        Severity::Risk => "error",
        Severity::Weakness => "warning",
        Severity::Observation => "note",
    }
}

/// The name of a rule in SARIF: the part of its identifier after the namespace in upper camel case
/// (`perfectxl/double-count` is `DoubleCount`).
fn rule_name(id: RuleId) -> String {
    id.rsplit('/')
        .next()
        .unwrap_or(id)
        .split('-')
        .map(|word| {
            let mut letters = word.chars();
            letters.next().map_or_else(String::new, |first| {
                first.to_uppercase().chain(letters).collect()
            })
        })
        .collect()
}

/// A path as a URI reference: `\` is `/`, every byte that is not unreserved, `/` or the `:` of a drive is escaped,
/// and an absolute path (`/books/a.xlsx`, `C:\books\a.xlsx`) is a `file` URI.
fn uri_of(path: &str) -> String {
    let path = path.replace('\\', "/");
    let bytes = path.as_bytes();
    let drive = bytes.len() >= 2 && bytes[0].is_ascii_alphabetic() && bytes[1] == b':';
    let escaped: String = bytes
        .iter()
        .enumerate()
        .map(|(at, byte)| {
            if byte.is_ascii_alphanumeric() || b"-._~/".contains(byte) || (drive && at == 1) {
                char::from(*byte).to_string()
            } else {
                format!("%{byte:02X}")
            }
        })
        .collect();
    if drive {
        format!("file:///{escaped}")
    } else if escaped.starts_with('/') {
        format!("file://{escaped}")
    } else {
        escaped
    }
}

/// A sheet and its cells as a reference, the name quoted when it is not letters, digits and `_` only.
fn qualified(sheet: &str, cells: Option<&str>) -> String {
    let plain = !sheet.is_empty() && sheet.chars().all(|c| c.is_alphanumeric() || c == '_');
    let sheet = if plain {
        sheet.to_owned()
    } else {
        format!("'{}'", sheet.replace('\'', "''"))
    };
    cells.map_or_else(|| sheet.clone(), |cells| format!("{sheet}!{cells}"))
}

/// The report as a SARIF 2.1.0 log of one run: the rules of `rules` as the rules of the tool, with their identifier
/// and name, and each finding as a result with its rule, its level (`error` for a risk, `warning` for a weakness,
/// `note` for an observation), its message, the book at `book` as its artifact and its sheet and cells as a
/// logical location.
#[must_use]
pub fn write_sarif(report: &Report, workbook: &Workbook, rules: &[RuleId], book: &str) -> String {
    let sheets = sheet_names(workbook);
    let descriptors: Vec<Value> = rules
        .iter()
        .map(|id| json!({ "id": id, "name": rule_name(id) }))
        .collect();
    let uri = uri_of(book);
    let results: Vec<Value> = report
        .violations()
        .iter()
        .map(|violation| {
            let place = place(violation.scope, &sheets);
            let mut location = json!({
                "physicalLocation": { "artifactLocation": { "uri": uri, "index": 0 } }
            });
            if let Some(sheet) = &place.sheet {
                location["logicalLocations"] = json!([{
                    "name": place.cells.clone().unwrap_or_else(|| sheet.clone()),
                    "fullyQualifiedName": qualified(sheet, place.cells.as_deref()),
                }]);
            }
            let mut result = json!({
                "ruleId": violation.rule,
                "level": level(violation.severity),
                "message": { "text": violation.message },
                "locations": [location],
            });
            if let Some(index) = rules.iter().position(|id| *id == violation.rule) {
                result["ruleIndex"] = json!(index);
            }
            result
        })
        .collect();
    let mut driver = json!({
        "name": "sheetrs",
        "version": env!("CARGO_PKG_VERSION"),
        "rules": descriptors,
    });
    let repository = env!("CARGO_PKG_REPOSITORY");
    if !repository.is_empty() {
        driver["informationUri"] = json!(repository);
    }
    let log = json!({
        "$schema": "https://json.schemastore.org/sarif-2.1.0.json",
        "version": "2.1.0",
        "runs": [{
            "tool": { "driver": driver },
            "artifacts": [{ "location": { "uri": uri } }],
            "results": results,
        }],
    });
    let mut out = format!("{log:#}");
    out.push('\n');
    out
}

#[cfg(test)]
mod tests {
    use sheetrs_core::CellPos;

    use super::*;

    fn book() -> Workbook {
        let mut workbook = Workbook::new();
        for name in ["Data", "My Sheet"] {
            workbook.sheet_builder(name).finish();
        }
        workbook
    }

    fn report() -> Report {
        let at = |row, col| CellPos { row, col };
        Report::new(vec![
            Violation {
                rule: "perfectxl/excel-error",
                scope: Scope::Range(1, at(0, 0), at(1, 1)),
                severity: Severity::Risk,
                message: "Error values in A1:B2".to_owned(),
            },
            Violation {
                rule: "perfectxl/date-1904-system-enabled",
                scope: Scope::Book,
                severity: Severity::Weakness,
                message: "1904".to_owned(),
            },
            Violation {
                rule: "sheetrs/empty-sheet",
                scope: Scope::Sheet(0),
                severity: Severity::Weakness,
                message: "Empty sheet: Data".to_owned(),
            },
            Violation {
                rule: "perfectxl/excel-error",
                scope: Scope::Cell(1, at(4, 2)),
                severity: Severity::Weakness,
                message: "Error constant".to_owned(),
            },
        ])
    }

    #[test]
    fn the_text_is_grouped_by_sheet_and_rule() {
        assert_eq!(
            write_text(&report(), &book()),
            "workbook
  perfectxl/date-1904-system-enabled
    weakness    1904
sheet Data
  sheetrs/empty-sheet
    weakness    Empty sheet: Data
sheet My Sheet
  perfectxl/excel-error
    risk        A1:B2  Error values in A1:B2
    weakness    C5  Error constant
4 findings: 1 risk, 3 weakness, 0 observation
"
        );
    }

    #[test]
    fn the_json_is_a_list_of_findings_with_their_place() {
        let findings: Value = serde_json::from_str(&write_json(&report(), &book())).expect("json");
        assert_eq!(
            findings,
            json!([
                {"rule": "perfectxl/excel-error", "severity": "risk", "scope": "range", "sheet": "My Sheet",
                 "range": "A1:B2", "message": "Error values in A1:B2"},
                {"rule": "perfectxl/date-1904-system-enabled", "severity": "weakness", "scope": "workbook",
                 "sheet": null, "range": null, "message": "1904"},
                {"rule": "sheetrs/empty-sheet", "severity": "weakness", "scope": "sheet", "sheet": "Data",
                 "range": null, "message": "Empty sheet: Data"},
                {"rule": "perfectxl/excel-error", "severity": "weakness", "scope": "cell", "sheet": "My Sheet",
                 "range": "C5", "message": "Error constant"},
            ])
        );
    }

    const SARIF_RULES: [&str; 3] = [
        "perfectxl/excel-error",
        "perfectxl/date-1904-system-enabled",
        "sheetrs/empty-sheet",
    ];

    fn sarif() -> Value {
        serde_json::from_str(&write_sarif(
            &report(),
            &book(),
            &SARIF_RULES,
            "books/año 1.xlsx",
        ))
        .expect("json")
    }

    #[test]
    fn the_sarif_log_states_its_version() {
        assert_eq!(sarif()["version"], "2.1.0");
    }

    #[test]
    fn the_sarif_log_names_the_tool() {
        let log = sarif();
        let driver = &log["runs"][0]["tool"]["driver"];
        assert_eq!(driver["name"], "sheetrs");
    }

    #[test]
    fn the_sarif_log_lists_its_rules_by_id_and_name() {
        let log = sarif();
        let driver = &log["runs"][0]["tool"]["driver"];
        assert_eq!(
            driver["rules"][0],
            json!({"id": "perfectxl/excel-error", "name": "ExcelError"})
        );
        assert_eq!(driver["rules"][1]["name"], "Date1904SystemEnabled");
    }

    #[test]
    fn the_sarif_log_writes_the_uri_of_the_book_escaped() {
        assert_eq!(
            sarif()["runs"][0]["artifacts"][0]["location"]["uri"],
            "books/a%C3%B1o%201.xlsx"
        );
    }

    #[test]
    fn the_sarif_log_has_a_result_for_each_finding() {
        assert_eq!(
            sarif()["runs"][0]["results"]
                .as_array()
                .expect("results")
                .len(),
            4
        );
    }

    #[test]
    fn a_sarif_result_gives_its_rule_level_message_and_locations() {
        assert_eq!(
            sarif()["runs"][0]["results"][0],
            json!({
                "ruleId": "perfectxl/excel-error",
                "ruleIndex": 0,
                "level": "error",
                "message": {"text": "Error values in A1:B2"},
                "locations": [{
                    "physicalLocation": {"artifactLocation": {"uri": "books/a%C3%B1o%201.xlsx", "index": 0}},
                    "logicalLocations": [{"name": "A1:B2", "fullyQualifiedName": "'My Sheet'!A1:B2"}],
                }],
            })
        );
    }

    #[test]
    fn a_sarif_result_of_a_finding_without_a_place_has_no_logical_location() {
        let log = sarif();
        let result = &log["runs"][0]["results"][1];
        assert!(result["locations"][0].get("logicalLocations").is_none());
    }

    #[test]
    fn a_sarif_result_of_a_finding_without_a_place_has_its_level() {
        assert_eq!(sarif()["runs"][0]["results"][1]["level"], "warning");
    }

    #[test]
    fn a_sarif_result_of_a_finding_in_a_sheet_names_the_sheet() {
        assert_eq!(
            sarif()["runs"][0]["results"][2]["locations"][0]["logicalLocations"][0]["fullyQualifiedName"],
            "Data"
        );
    }

    #[test]
    fn every_sarif_result_points_to_its_rule() {
        let log = sarif();
        for result in log["runs"][0]["results"].as_array().expect("results") {
            let index =
                usize::try_from(result["ruleIndex"].as_u64().expect("index")).expect("index");
            assert_eq!(result["ruleId"], SARIF_RULES[index]);
        }
    }

    #[test]
    fn every_sarif_result_has_a_level_of_the_standard() {
        let log = sarif();
        for result in log["runs"][0]["results"].as_array().expect("results") {
            assert!(
                ["error", "warning", "note"].contains(&result["level"].as_str().expect("level")),
                "{result}"
            );
        }
    }

    #[test]
    fn an_observation_is_a_note_in_the_sarif_log() {
        let report = Report::new(vec![Violation {
            rule: "sheetrs/empty-sheet",
            scope: Scope::Sheet(0),
            severity: Severity::Observation,
            message: "Empty sheet: Data".to_owned(),
        }]);
        let log: Value = serde_json::from_str(&write_sarif(
            &report,
            &book(),
            &["sheetrs/empty-sheet"],
            "a.xlsx",
        ))
        .expect("json");
        assert_eq!(log["runs"][0]["results"][0]["level"], "note");
    }

    #[test]
    fn an_absolute_path_is_a_file_uri() {
        assert_eq!(uri_of("/books/a b.xlsx"), "file:///books/a%20b.xlsx");
        assert_eq!(uri_of("C:\\books\\a.xlsx"), "file:///C:/books/a.xlsx");
    }

    #[test]
    fn a_relative_path_is_kept_as_it_is() {
        assert_eq!(uri_of("books/a.xlsx"), "books/a.xlsx");
    }
}
