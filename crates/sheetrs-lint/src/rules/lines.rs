//! The rules about the rows and columns of a sheet.

use sheetrs_core::{CellPos, LineVisibility, Workbook};

use crate::groups::cell_text;
use crate::{Config, Rule, RuleId, Scope, Severity, Violation};

/// `perfectxl/hidden-rows`: a run of hidden columns and a run of hidden rows, whether the file hid them by hand, by a filter or in a
/// collapsed group; what is in them is not looked at, so an empty hidden line is reported too. Adjacent and overlapping
/// ranges are merged first, so columns B, C and D hidden one by one are one violation. One violation of the sheet for
/// each run, the columns before the rows, each written as `B:D`, `3:7` or alone.
pub struct HiddenLines;

impl Rule for HiddenLines {
    fn id(&self) -> RuleId {
        "perfectxl/hidden-rows"
    }

    fn ids(&self) -> Vec<RuleId> {
        vec!["perfectxl/hidden-rows", "perfectxl/hidden-columns"]
    }

    fn check(&mut self, workbook: &Workbook, _: &Config, found: &mut Vec<Violation>) {
        for (sheet, view) in workbook.sheets().enumerate() {
            let hidden = |lines: Vec<(u32, u32, bool)>| {
                let mut runs: Vec<(u32, u32)> = lines
                    .into_iter()
                    .filter(|(_, _, hidden)| *hidden)
                    .map(|(first, last, _)| (first, last))
                    .collect();
                runs.sort_unstable();
                let mut merged: Vec<(u32, u32)> = Vec::new();
                for (first, last) in runs {
                    match merged.last_mut() {
                        Some((_, end)) if first <= end.saturating_add(1) => *end = (*end).max(last),
                        _ => merged.push((first, last)),
                    }
                }
                merged
            };
            let shown = |attrs: &sheetrs_core::LineAttrs| attrs.visibility != LineVisibility::Shown;
            let columns = hidden(
                view.column_attrs()
                    .map(|(first, last, attrs)| (first, last, shown(attrs)))
                    .collect(),
            );
            let rows = hidden(
                view.row_attrs()
                    .map(|(first, last, attrs)| (first, last, shown(attrs)))
                    .collect(),
            );
            let letters = |col: u32| {
                let text = cell_text(CellPos { row: 0, col });
                text.trim_end_matches(|character: char| character.is_ascii_digit())
                    .to_owned()
            };
            for (first, last) in columns {
                let run = if first == last {
                    letters(first)
                } else {
                    format!("{}:{}", letters(first), letters(last))
                };
                found.push(Violation {
                    rule: "perfectxl/hidden-columns",
                    scope: Scope::Sheet(sheet),
                    severity: Severity::Weakness,
                    message: format!("Hidden columns: {run}"),
                });
            }
            for (first, last) in rows {
                let run = if first == last {
                    (u64::from(first) + 1).to_string()
                } else {
                    format!("{}:{}", u64::from(first) + 1, u64::from(last) + 1)
                };
                found.push(Violation {
                    rule: self.id(),
                    scope: Scope::Sheet(sheet),
                    severity: Severity::Weakness,
                    message: format!("Hidden rows: {run}"),
                });
            }
        }
    }
}

#[cfg(test)]
mod tests {
    use sheetrs_core::LineAttrs;

    use super::*;
    use crate::Linter;

    fn hidden() -> LineAttrs {
        LineAttrs {
            visibility: LineVisibility::Hidden,
            ..LineAttrs::default()
        }
    }

    #[test]
    fn hidden_runs_are_merged_and_the_columns_come_before_the_rows() {
        let mut workbook = Workbook::new();
        let mut sheet = workbook.sheet_builder("Data");
        sheet.set_column_attrs(1, 1, &hidden());
        sheet.set_column_attrs(2, 3, &hidden());
        sheet.set_column_attrs(6, 6, &hidden());
        sheet.set_row_attrs(2, &hidden());
        sheet.set_row_run(4, 6, &hidden());
        sheet.set_row_attrs(9, &LineAttrs::default());
        sheet.finish();
        let messages: Vec<String> = Linter::default()
            .lint(&workbook)
            .violations()
            .iter()
            .filter(|violation| violation.rule.starts_with("perfectxl/hidden-"))
            .map(|violation| violation.message.clone())
            .collect();
        assert_eq!(
            messages,
            [
                "Hidden columns: B:D",
                "Hidden columns: G",
                "Hidden rows: 3",
                "Hidden rows: 5:7",
            ]
        );
    }
}
