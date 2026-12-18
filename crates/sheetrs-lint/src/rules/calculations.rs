//! The rules about formulas that may calculate something other than what was meant.

use crate::{Config, FormulaCell, Rule, RuleId, Scope, Severity, Violation};

/// `perfectxl/double-operator`: two arithmetic operators in a row (`A1++B1`, `A1+-B1`, `A1**B1`), a typo or what an edit left.
/// A pair is `+` or `-` followed by `+ - * / ^`, or `*`, `/` or `^` followed by `* / ^`, with spaces allowed
/// between them; a sign after `*`, `/` or `^`, a leading sign, and what is inside a string are not pairs, and
/// `--` is let pass when the parameter says so. Only the first pair of a cell is reported.
pub struct DoubleOperator;

impl Rule for DoubleOperator {
    fn id(&self) -> RuleId {
        "perfectxl/double-operator"
    }

    fn reads_formulas(&self) -> bool {
        true
    }

    fn check_formula(&mut self, formula: &FormulaCell<'_>, _: &Config, found: &mut Vec<Violation>) {
        if let Some(pair) = first_pair(formula.text) {
            found.push(Violation {
                rule: self.id(),
                scope: Scope::Cell(formula.sheet, formula.pos),
                // A double minus does the opposite of one minus and is hard to see.
                severity: if pair == "--" {
                    Severity::Risk
                } else {
                    Severity::Weakness
                },
                message: format!(
                    "Double operator \"{pair}\" found in formula. This may indicate a typo."
                ),
            });
        }
    }
}

/// The first pair of operators of the text, as its two characters.
fn first_pair(text: &str) -> Option<String> {
    // A string is one operand: a letter stands for it, so that what is around it is not joined.
    let mut code = String::with_capacity(text.len());
    let mut in_string = false;
    for character in text.chars() {
        if character == '"' {
            if !in_string {
                code.push('S');
            }
            in_string = !in_string;
        } else if !in_string {
            code.push(character);
        }
    }
    let operators: Vec<char> = code
        .chars()
        .filter(|character| !character.is_whitespace())
        .collect();
    operators.windows(2).find_map(|pair| {
        let (first, second) = (pair[0], pair[1]);
        let is_pair = match first {
            '+' | '-' => matches!(second, '+' | '-' | '*' | '/' | '^'),
            '*' | '/' | '^' => matches!(second, '*' | '/' | '^'),
            '%' => second == '%',
            _ => false,
        };
        is_pair.then(|| format!("{first}{second}"))
    })
}

#[cfg(test)]
mod tests {
    use sheetrs_core::{Cell, CellPos, Formula, Value, Workbook};

    use super::*;
    use crate::Linter;

    fn pair(text: &str) -> Option<String> {
        first_pair(&format!("={text}"))
    }

    fn reported(text: &str, config: Config) -> Vec<String> {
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
            .filter(|violation| violation.rule == "perfectxl/double-operator")
            .map(|violation| violation.message.clone())
            .collect()
    }

    #[test]
    fn two_operators_in_a_row_are_a_pair() {
        for (text, expected) in [
            ("A1++B1", "++"),
            ("A1+-B1", "+-"),
            ("A1**B1", "**"),
            ("A1+ *B1", "+*"),
            ("A1^^2", "^^"),
            ("A1*/B1", "*/"),
            ("A1%%", "%%"),
        ] {
            assert_eq!(pair(text).as_deref(), Some(expected), "{text}");
        }
    }

    #[test]
    fn a_sign_after_a_product_or_at_the_start_is_not_a_pair() {
        for text in ["A1*-B1", "A1/-B1", "A1^-2", "-A1", "A1=-B1", "\"a--b\"&A1"] {
            assert_eq!(pair(text), None, "{text}");
        }
    }

    /// The severities of the findings of the double operator in a sheet whose only formula is `text`.
    fn severities(text: &str) -> Vec<Severity> {
        {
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
            Linter::new(Config::default())
                .lint(&workbook)
                .violations()
                .iter()
                .filter(|violation| violation.rule == "perfectxl/double-operator")
                .map(|violation| violation.severity)
                .collect::<Vec<_>>()
        }
    }

    #[test]
    fn a_double_minus_is_a_risk() {
        assert_eq!(severities("--A1"), [Severity::Risk]);
    }

    #[test]
    fn the_other_pairs_of_operators_are_a_weakness() {
        assert_eq!(severities("A1+-B1"), [Severity::Weakness]);
    }

    #[test]
    fn a_cell_is_reported_once_with_the_text_of_the_formula() {
        assert_eq!(
            reported("A1++B1--C1", Config::default()),
            ["Double operator \"++\" found in formula. This may indicate a typo."]
        );
    }

    #[test]
    fn a_string_between_operators_does_not_join_them() {
        assert_eq!(pair("A1+\"x\"-2"), None);
    }

    #[test]
    fn a_formula_the_model_cannot_read_is_still_read_as_text() {
        assert_eq!(
            reported("A1**B1", Config::default()),
            ["Double operator \"**\" found in formula. This may indicate a typo."]
        );
    }
}
