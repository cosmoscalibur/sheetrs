//! The rules about how hard a formula is to read: `perfectxl/many-nested-functions`, `perfectxl/many-operations`, `perfectxl/many-references` and `perfectxl/long-formula` follow the checks
//! Many Nested Functions, Many Operations, Many References and Long Formula of `PerfectXL`, and `sheetrs/nested-if` is a rule
//! of the project.
//!
//! The four are one chain evaluated on the tree of each formula: the first that fires ends the examination of the
//! cell, because each of the later ones is documented as not firing when an earlier one did. The severity depends
//! on the count: weakness from the first step, risk from the second.

use std::collections::HashSet;

use sheetrs_formula::ast::{Expr, Function, Kind};

use crate::config::Steps;
use crate::formulas::{self, mask_quoted};
use crate::{Config, FormulaCell, Rule, RuleId, Scope, Severity, Violation};

/// `perfectxl/many-nested-functions`, `perfectxl/many-operations`, `perfectxl/many-references` and `perfectxl/long-formula`. A formula that the model cannot read is not examined.
///
/// - `perfectxl/many-nested-functions`: a chain of nested calls (a call inside an argument of another, however many operators or groups lie
///   between them) at least as long as `nested_calls.weakness`.
/// - `perfectxl/many-operations`: at least `operations.weakness` distinct functions and operators together.
/// - `perfectxl/many-references`: at least `references.weakness` references; a range is one reference.
/// - `perfectxl/long-formula`: at least `formula_length` characters, without the `=`.
pub struct FormulaComplexity;

impl Rule for FormulaComplexity {
    fn id(&self) -> RuleId {
        "perfectxl/many-nested-functions"
    }

    fn ids(&self) -> Vec<RuleId> {
        vec![
            "perfectxl/many-nested-functions",
            "perfectxl/many-operations",
            "perfectxl/many-references",
            "perfectxl/long-formula",
        ]
    }

    fn reads_formulas(&self) -> bool {
        true
    }

    fn check_formula(
        &mut self,
        formula: &FormulaCell<'_>,
        config: &Config,
        found: &mut Vec<Violation>,
    ) {
        let FormulaCell {
            sheet,
            pos,
            tree: Some(tree),
            text,
            ..
        } = *formula
        else {
            return;
        };
        let mut report = |rule: RuleId, severity: Severity, message: String| {
            found.push(Violation {
                rule,
                scope: Scope::Cell(sheet, pos),
                severity,
                message,
            });
        };
        let chain = call_chain(tree);
        if let Some(severity) = grade(chain, config.nested_calls) {
            report(
                "perfectxl/many-nested-functions",
                severity,
                format!("Formula with {chain} nested function calls."),
            );
            return;
        }
        let operations = distinct_operations(tree);
        if let Some(severity) = grade(operations, config.operations) {
            report(
                "perfectxl/many-operations",
                severity,
                format!("Formula with {operations} different functions and operators."),
            );
            return;
        }
        let references = count_references(tree);
        if let Some(severity) = grade(references, config.references) {
            report(
                "perfectxl/many-references",
                severity,
                format!("Formula with {references} references."),
            );
            return;
        }
        let length = visible_length(text.strip_prefix('=').unwrap_or(text));
        if length >= config.formula_length {
            report(
                "perfectxl/long-formula",
                Severity::Weakness,
                format!("Long formula ({length} characters)."),
            );
        }
    }
}

/// `sheetrs/nested-if`: `IF` calls nested deeper than `max_if_nesting`. A rule of the project, with no check of `PerfectXL` or
/// `ExceLint` behind it; it does not end the examination of the cell by the other rules.
pub struct NestedIf;

impl Rule for NestedIf {
    fn id(&self) -> RuleId {
        "sheetrs/nested-if"
    }

    fn reads_formulas(&self) -> bool {
        true
    }

    fn check_formula(
        &mut self,
        formula: &FormulaCell<'_>,
        config: &Config,
        found: &mut Vec<Violation>,
    ) {
        let depth = if_nesting(&mask_quoted(formula.text));
        if depth > config.max_if_nesting {
            found.push(Violation {
                rule: "sheetrs/nested-if",
                scope: Scope::Cell(formula.sheet, formula.pos),
                severity: Severity::Weakness,
                message: format!(
                    "Deeply nested IF statements ({depth} levels). Consider lookup tables or IFS."
                ),
            });
        }
    }
}

/// The severity that `count` earns under `steps`, if it earns one.
fn grade(count: usize, steps: Steps) -> Option<Severity> {
    if count >= steps.risk {
        Some(Severity::Risk)
    } else if count >= steps.weakness {
        Some(Severity::Weakness)
    } else {
        None
    }
}

/// The longest chain of calls, each inside an argument of the one before.
fn call_chain(expression: &Expr) -> usize {
    let below = |inner: &Expr| call_chain(inner);
    match &expression.kind {
        Kind::Call { arguments, .. } => {
            1 + arguments
                .iter()
                .map(|argument| below(&argument.value))
                .max()
                .unwrap_or(0)
        }
        Kind::Unary(_, inner) | Kind::Percent(inner, _) | Kind::Group(inner, _) => below(inner),
        Kind::Chain { first, links } => links
            .iter()
            .map(|link| below(&link.operand))
            .fold(below(first), usize::max),
        Kind::Array(rows, _) => rows
            .iter()
            .flatten()
            .map(|(item, _)| below(item))
            .max()
            .unwrap_or(0),
        _ => 0,
    }
}

/// The functions (by name) and the operators (by kind) that the formula uses, each counted once.
fn distinct_operations(expression: &Expr) -> usize {
    let mut seen: HashSet<String> = HashSet::new();
    formulas::walk(expression, &mut |node| match &node.kind {
        Kind::Call { function, .. } => {
            let (Function::Known(name) | Function::UserDefined(name) | Function::Unknown(name)) =
                function;
            seen.insert(name.to_ascii_uppercase());
        }
        Kind::Unary(signs, _) => {
            for sign in signs {
                seen.insert(format!("unary {:?}", sign.operator));
            }
        }
        Kind::Percent(..) => {
            seen.insert("percent".to_owned());
        }
        Kind::Chain { links, .. } => {
            for link in links {
                seen.insert(format!("{:?}", link.operator));
            }
        }
        _ => {}
    });
    seen.len()
}

/// The references of the formula; a range is one.
fn count_references(expression: &Expr) -> usize {
    let mut count = 0;
    formulas::walk(expression, &mut |node| {
        if matches!(node.kind, Kind::Reference(_)) {
            count += 1;
        }
    });
    count
}

/// The most `IF` calls open at once: a call of `IF` alone (not the end of `SUMIF(`) and the parenthesis that closes
/// it, not the one of a call inside it.
fn if_nesting(masked: &str) -> usize {
    let bytes = masked.to_ascii_uppercase().into_bytes();
    let mut open: Vec<bool> = Vec::new();
    let (mut depth, mut deepest) = (0_usize, 0_usize);
    for (at, byte) in bytes.iter().enumerate() {
        match byte {
            b'(' => {
                let is_if = bytes[..at].ends_with(b"IF")
                    && !bytes[..at - 2].last().is_some_and(|before| {
                        before.is_ascii_alphanumeric() || matches!(before, b'_' | b'.')
                    });
                open.push(is_if);
                if is_if {
                    depth += 1;
                    deepest = deepest.max(depth);
                }
            }
            b')' if open.pop() == Some(true) => depth -= 1,
            _ => {}
        }
    }
    deepest
}

/// The characters of the formula as the application shows it: without the namespace of the functions that XLSX
/// writes (`_xlfn.`, `_xlws.`).
fn visible_length(text: &str) -> usize {
    let mut length = 0;
    let mut rest = text;
    let mut quote: Option<char> = None;
    while let Some(character) = rest.chars().next() {
        if quote.is_none()
            && let Some(after) = ["_xlfn.", "_xlws."]
                .iter()
                .find_map(|prefix| rest.strip_prefix(prefix))
        {
            rest = after;
            continue;
        }
        match quote {
            Some(open) if character == open => quote = None,
            None if character == '"' || character == '\'' => quote = Some(character),
            _ => {}
        }
        length += 1;
        rest = &rest[character.len_utf8()..];
    }
    length
}

#[cfg(test)]
mod tests {
    use sheetrs_core::{Cell, CellPos, Formula, Value, Workbook};

    use super::*;
    use crate::Linter;

    fn found(text: &str, config: Config) -> Vec<(RuleId, Severity)> {
        let mut workbook = Workbook::new();
        let mut sheet = workbook.sheet_builder("Data");
        sheet
            .set(
                CellPos { row: 0, col: 0 },
                &Cell {
                    value: Value::Number(0.0),
                    formula: Some(Formula::Text(text.to_owned())),
                    stale: false,
                },
            )
            .expect("cell");
        sheet.finish();
        Linter::new(config)
            .lint(&workbook)
            .violations()
            .iter()
            .filter(|violation| {
                [
                    "perfectxl/many-nested-functions",
                    "perfectxl/many-operations",
                    "perfectxl/many-references",
                    "perfectxl/long-formula",
                    "sheetrs/nested-if",
                ]
                .contains(&violation.rule)
            })
            .map(|violation| (violation.rule, violation.severity))
            .collect()
    }

    fn ifs(depth: usize) -> String {
        let mut text = String::new();
        for _ in 0..depth {
            text.push_str("IF(A1>0,1,");
        }
        text.push('0');
        text.push_str(&")".repeat(depth));
        text
    }

    fn nested(calls: usize) -> String {
        format!("{}A1{}", "ABS(".repeat(calls), ")".repeat(calls))
    }

    #[test]
    fn five_nested_ifs_are_not_reported_as_nested_if() {
        assert!(
            !found(&ifs(5), Config::default())
                .iter()
                .any(|(rule, _)| *rule == "sheetrs/nested-if")
        );
    }

    #[test]
    fn six_nested_ifs_are_reported_as_nested_if() {
        assert!(
            found(&ifs(6), Config::default()).contains(&("sheetrs/nested-if", Severity::Weakness))
        );
    }

    #[test]
    fn six_nested_ifs_are_reported_as_a_chain_of_calls_besides() {
        assert!(
            found(&ifs(6), Config::default())
                .contains(&("perfectxl/many-nested-functions", Severity::Weakness))
        );
    }

    #[test]
    fn the_end_of_another_function_is_not_an_if() {
        assert_eq!(if_nesting("=SUMIF(A1:A3,\">0\")"), 0);
    }

    #[test]
    fn the_end_of_another_function_inside_an_if_does_not_count_as_an_if() {
        assert_eq!(if_nesting("=IF(SUMIF(A1:A3,1)>0,IF(A1,1,2),3)"), 2);
    }

    #[test]
    fn a_chain_of_four_calls_is_not_reported() {
        assert_eq!(found(&nested(4), Config::default()), []);
    }

    #[test]
    fn a_chain_of_five_or_six_calls_is_a_weakness() {
        for length in [5, 6] {
            assert_eq!(
                found(&nested(length), Config::default()),
                [("perfectxl/many-nested-functions", Severity::Weakness)],
                "{length}"
            );
        }
    }

    #[test]
    fn a_chain_of_seven_calls_is_a_risk() {
        assert_eq!(
            found(&nested(7), Config::default()),
            [("perfectxl/many-nested-functions", Severity::Risk)]
        );
    }

    /// Many repeats of one operator are one operation.
    #[test]
    fn repeats_of_one_operator_are_one_operation() {
        assert_eq!(found("A1+A2+A3+A4+A5+A6+A7+A8+A9", Config::default()), []);
    }

    #[test]
    fn eight_distinct_functions_and_operators_are_a_weakness() {
        let eight = "SUM(A1)+ABS(A1)-MAX(A1)*MIN(A1)/AVERAGE(A1)";
        assert_eq!(
            found(eight, Config::default()),
            [("perfectxl/many-operations", Severity::Weakness)]
        );
    }

    #[test]
    fn ten_distinct_functions_and_operators_are_a_risk() {
        let ten = "SUM(A1)+ABS(A1)-MAX(A1)*MIN(A1)/AVERAGE(A1)^COUNT(A1)&LEN(A1)";
        assert_eq!(
            found(ten, Config::default()),
            [("perfectxl/many-operations", Severity::Risk)]
        );
    }

    #[test]
    fn ten_references_are_a_weakness() {
        let ten = format!("SUM({})", ["A1"; 10].join(","));
        assert_eq!(
            found(&ten, Config::default()),
            [("perfectxl/many-references", Severity::Weakness)]
        );
    }

    #[test]
    fn twenty_references_are_a_risk() {
        let twenty = format!("SUM({})", ["A1"; 20].join(","));
        assert_eq!(
            found(&twenty, Config::default()),
            [("perfectxl/many-references", Severity::Risk)]
        );
    }

    #[test]
    fn a_range_is_one_reference() {
        assert_eq!(found("SUM(A1:B9999)", Config::default()), []);
    }

    #[test]
    fn a_long_formula_is_reported_when_no_other_rule_fires() {
        let long = format!("A1{}", "+1".repeat(100));
        assert_eq!(
            found(&long, Config::default()),
            [("perfectxl/long-formula", Severity::Weakness)]
        );
    }

    #[test]
    fn a_long_formula_is_not_reported_when_another_rule_fires() {
        let config = Config::default();
        let long = format!("A1{}", "+1".repeat(100));
        let also_many = format!("{long}+{}", ["B1"; 10].join("+"));
        assert_eq!(
            found(&also_many, config),
            [("perfectxl/many-references", Severity::Weakness)]
        );
    }

    #[test]
    fn the_length_does_not_count_the_namespace() {
        assert_eq!(
            visible_length("=_xlfn.CONCAT(A1)"),
            "=CONCAT(A1)".chars().count()
        );
    }

    #[test]
    fn the_length_counts_a_character_of_several_bytes_once() {
        assert_eq!(visible_length("=\"ñ\""), 4);
    }
}
