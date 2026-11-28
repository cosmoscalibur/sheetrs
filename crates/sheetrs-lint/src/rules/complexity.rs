//! The rules about how hard a formula is to read: the chain `CPX504` to `CPX509`.
//!
//! One rule evaluates the chain for each formula cell, because the first finding is the more specific advice and
//! a cell is not buried under overlapping complaints: `CPX504` (depth of `IF`), then `CPX505` (depth of parentheses),
//! then `CPX506` (operators) end the examination of the cell when they fire; `CPX508` (references) is
//! evaluated when `CPX506` did not fire, and `CPX509` (length) when `CPX505` did not, so a cell can carry both.
//! The counts are made on the text of the formula in the grammar of XLSX, outside string literals and quoted
//! sheet names.

use sheetrs_core::Workbook;

use crate::{Config, Rule, RuleId, Scope, Severity, Violation, formulas};

/// `CPX504`, `CPX505`, `CPX506`, `CPX508` and `CPX509`.
pub struct FormulaComplexity;

impl Rule for FormulaComplexity {
    fn id(&self) -> RuleId {
        "CPX504"
    }

    fn check(&self, workbook: &Workbook, config: &Config, found: &mut Vec<Violation>) {
        formulas::each(workbook, |sheet, pos, text| {
            let scope = Scope::Cell(sheet, pos);
            let mut report = |rule: RuleId, message: String| {
                found.push(Violation {
                    rule,
                    scope,
                    severity: Severity::Warning,
                    message,
                });
            };
            let masked = mask_quoted(text);
            let if_depth = if_nesting(&masked);
            if if_depth > config.max_if_nesting {
                report(
                    "CPX504",
                    format!(
                        "Deeply nested IF statements ({if_depth} levels). Consider lookup tables or IFS."
                    ),
                );
                return;
            }
            let depth = parenthesis_depth(&masked);
            if depth > config.max_formula_nesting {
                report(
                    "CPX505",
                    format!("Formula with deep nesting ({depth} levels). Consider simplifying."),
                );
                return;
            }
            let operations = count_operators(&masked);
            if operations > config.max_operations {
                report(
                    "CPX506",
                    format!("Formula with many operations ({operations})."),
                );
                return;
            }
            let references = count_references(&masked);
            if references > config.max_references {
                report(
                    "CPX508",
                    format!("Formula with many references ({references})."),
                );
            }
            let length = visible_length(text);
            if length > config.max_formula_length {
                report("CPX509", format!("Long formula ({length} characters)."));
            }
        });
    }
}

/// The text with what is inside string literals and quoted sheet names replaced by spaces, the quotes kept, so that
/// what is left is code.
fn mask_quoted(text: &str) -> String {
    let mut out = String::with_capacity(text.len());
    let mut quote: Option<char> = None;
    for character in text.chars() {
        match quote {
            Some(open) if character == open => {
                out.push(character);
                quote = None;
            }
            Some(_) => out.push(' '),
            None => {
                out.push(character);
                if character == '"' || character == '\'' {
                    quote = Some(character);
                }
            }
        }
    }
    out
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

/// The most parentheses open at once, of calls and of groups.
fn parenthesis_depth(masked: &str) -> usize {
    let (mut depth, mut deepest) = (0_usize, 0_usize);
    for character in masked.chars() {
        match character {
            '(' => {
                depth += 1;
                deepest = deepest.max(depth);
            }
            ')' => depth = depth.saturating_sub(1),
            _ => {}
        }
    }
    deepest
}

/// The operators `+ - * / ^ & = < >`, where `<=`, `>=` and `<>` count once; the leading `=` is not one.
fn count_operators(masked: &str) -> usize {
    let bytes = masked.as_bytes();
    let (mut count, mut at) = (0, usize::from(bytes.first() == Some(&b'=')));
    while at < bytes.len() {
        match bytes[at] {
            b'+' | b'-' | b'*' | b'/' | b'^' | b'&' | b'=' => count += 1,
            b'<' | b'>' => {
                count += 1;
                if matches!(bytes.get(at + 1), Some(b'=' | b'>')) {
                    at += 1;
                }
            }
            _ => {}
        }
        at += 1;
    }
    count
}

/// The tokens of the form `A1`, `$B$2` or `AB12`: one to three letters, then digits. Both ends of a range count.
fn count_references(masked: &str) -> usize {
    let bytes = masked.as_bytes();
    let (mut count, mut at) = (0, usize::from(bytes.first() == Some(&b'=')));
    while at < bytes.len() {
        let start = at;
        if bytes[at] == b'$' {
            at += 1;
        }
        let letters = at;
        while at < bytes.len() && bytes[at].is_ascii_alphabetic() {
            at += 1;
        }
        if at == letters || at - letters > 3 {
            at = start + 1;
            continue;
        }
        if bytes.get(at) == Some(&b'$') {
            at += 1;
        }
        let digits = at;
        while at < bytes.len() && bytes[at].is_ascii_digit() {
            at += 1;
        }
        if at == digits
            || bytes
                .get(at)
                .is_some_and(|next| next.is_ascii_alphanumeric() || *next == b'_')
        {
            at = start + 1;
            continue;
        }
        count += 1;
    }
    count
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
    use sheetrs_core::{Cell, CellPos, Formula, Value};

    use super::*;
    use crate::Linter;

    fn found(text: &str, config: Config) -> Vec<(RuleId, String)> {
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
            .filter(|violation| violation.rule.starts_with("CPX5"))
            .map(|violation| (violation.rule, violation.message.clone()))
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

    #[test]
    fn deep_if_nesting_ends_the_examination_of_the_cell() {
        assert_eq!(found(&ifs(5), Config::default()), []);
        assert_eq!(
            found(&ifs(6), Config::default()),
            [(
                "CPX504",
                "Deeply nested IF statements (6 levels). Consider lookup tables or IFS.".to_owned()
            )]
        );
    }

    #[test]
    fn the_end_of_another_function_is_not_an_if() {
        assert_eq!(if_nesting("=SUMIF(A1:A3,\">0\")"), 0);
        assert_eq!(if_nesting("=IF(SUMIF(A1:A3,1)>0,IF(A1,1,2),3)"), 2);
    }

    #[test]
    fn deep_parentheses_are_reported_after_the_ifs() {
        let text = "SUM(SUM(SUM(SUM(SUM(SUM(A1))))))";
        assert_eq!(
            found(text, Config::default()),
            [(
                "CPX505",
                "Formula with deep nesting (6 levels). Consider simplifying.".to_owned()
            )]
        );
    }

    #[test]
    fn many_operations_stop_the_references() {
        let text = "A1+A2+A3+A4+A5+A6+A7+A8+A9+B1+B2+B3";
        assert_eq!(
            found(text, Config::default()),
            [("CPX506", "Formula with many operations (11).".to_owned())]
        );
    }

    #[test]
    fn many_references_and_a_long_formula_can_both_be_reported() {
        let config = Config {
            max_operations: 100,
            max_formula_length: 20,
            ..Config::default()
        };
        let text = "SUM(A1,A2,A3,A4,A5,A6,A7,A8,A9,B1,B2)";
        assert_eq!(
            found(text, config),
            [
                ("CPX508", "Formula with many references (11).".to_owned()),
                ("CPX509", "Long formula (38 characters).".to_owned()),
            ]
        );
    }

    #[test]
    fn quoted_text_is_not_code() {
        assert_eq!(count_operators(&mask_quoted("=\"a+b-c\"&A1")), 1);
        assert_eq!(count_references(&mask_quoted("=\"A1 B2\"&'Q1 2024'!A1")), 1);
        assert_eq!(parenthesis_depth(&mask_quoted("=\"(((\"")), 0);
    }

    #[test]
    fn the_length_counts_characters_without_the_namespace() {
        assert_eq!(
            visible_length("=_xlfn.CONCAT(A1)"),
            "=CONCAT(A1)".chars().count()
        );
        assert_eq!(visible_length("=\"ñ\""), 4);
    }
}
