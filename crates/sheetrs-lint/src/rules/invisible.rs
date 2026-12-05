//! `perfectxl/invisible-cell-value`: content that the format of the cell keeps out of sight.

use sheetrs_core::{CellPos, ValueRef, Workbook};

use crate::groups::report;
use crate::{Config, Rule, RuleId, Severity, Violation};

/// `perfectxl/invisible-cell-value`: a cell that holds a value that cannot be seen, because the color of its text is the
/// color of its background or because its number format has only empty sections (`;;;`). A risk; the cells that touch
/// are one violation of the sheet. A text color or a background that is automatic or transparent is not compared,
/// since what shows then depends on the viewer. The conditional formats that hide a value are not read: their colors
/// are not in the model.
pub struct InvisibleCellValue;

impl Rule for InvisibleCellValue {
    fn id(&self) -> RuleId {
        "perfectxl/invisible-cell-value"
    }

    fn check(&mut self, workbook: &Workbook, _: &Config, found: &mut Vec<Violation>) {
        let mut cells: Vec<(usize, CellPos)> = Vec::new();
        for (sheet, view) in workbook.sheets().enumerate() {
            for (pos, cell) in view.cells() {
                if matches!(cell.value, ValueRef::Empty) {
                    continue;
                }
                let same_color = matches!(
                    (workbook.font_color_of(sheet, pos), workbook.background_of(sheet, pos)),
                    (Some(font), Some(background)) if font == background
                );
                if same_color || shows_nothing(workbook.number_format_of(sheet, pos)) {
                    cells.push((sheet, pos));
                }
            }
        }
        report(found, self.id(), Severity::Risk, &cells, |place| {
            format!("Cells whose value cannot be seen in range: {place}")
        });
    }
}

/// Whether a number format has no section that prints anything: only semicolons, as `;;;`.
fn shows_nothing(code: &str) -> bool {
    let trimmed = code.trim();
    trimmed.len() >= 2 && trimmed.bytes().all(|byte| byte == b';')
}

#[cfg(test)]
mod tests {
    use sheetrs_core::{Cell, CellStyle, Rgb, Value};

    use super::*;
    use crate::Linter;

    fn found(styles: &[(CellStyle, Value)]) -> Vec<String> {
        let mut workbook = Workbook::new();
        let ids: Vec<u32> = styles
            .iter()
            .map(|(style, _)| workbook.style_for(style.clone()))
            .collect();
        let mut sheet = workbook.sheet_builder("Data");
        for (row, ((_, value), id)) in styles.iter().zip(ids).enumerate() {
            let pos = CellPos {
                row: u32::try_from(row).expect("row"),
                col: 0,
            };
            sheet
                .set(
                    pos,
                    &Cell {
                        value: value.clone(),
                        formula: None,
                        stale: false,
                    },
                )
                .expect("cell");
            sheet.set_cell_style(pos, id);
        }
        sheet.finish();
        Linter::default()
            .lint(&workbook)
            .violations()
            .iter()
            .filter(|violation| violation.rule == "perfectxl/invisible-cell-value")
            .map(|violation| violation.message.clone())
            .collect()
    }

    #[test]
    fn text_of_the_color_of_its_background_and_a_format_of_nothing_are_invisible() {
        let white = Some(Rgb(0x00FF_FFFF));
        let same = CellStyle {
            font_color: white,
            background: white,
            ..CellStyle::default()
        };
        let different = CellStyle {
            font_color: Some(Rgb(0)),
            background: white,
            ..CellStyle::default()
        };
        let hidden = CellStyle::with_format(";;;");
        let automatic = CellStyle {
            background: white,
            ..CellStyle::default()
        };
        assert_eq!(
            found(&[
                (same, Value::Number(1.0)),
                (different, Value::Number(2.0)),
                (hidden, Value::Number(3.0)),
                (automatic, Value::Number(4.0)),
            ]),
            [
                "Cells whose value cannot be seen in range: A1",
                "Cells whose value cannot be seen in range: A3",
            ]
        );
    }
}
