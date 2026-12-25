//! The data of a workbook that the linter reads, written as `oracle/dump_lint_data.py` writes what
//! the office has, so that the model and the oracle compare line by line.

use std::path::{Path, PathBuf};
use std::process::Command;

use sheetrs_core::{
    CalculationMode, CellPos, ConditionOperator, ConditionalEntry, FormulaRef, LinkUpdate, Workbook,
};

use crate::oracle::Error;

const SCRIPT: &str = concat!(env!("CARGO_MANIFEST_DIR"), "/oracle/dump_lint_data.py");
/// The rows and columns of the window of each sheet whose cells the script reports.
const WINDOW: (u32, u32) = (30, 12);

/// The number that the API of the office gives a conditional operator.
fn operator_number(operator: ConditionOperator) -> u8 {
    use ConditionOperator as Op;
    match operator {
        Op::Equal => 0,
        Op::Less => 1,
        Op::Greater => 2,
        Op::LessEqual => 3,
        Op::GreaterEqual => 4,
        Op::NotEqual => 5,
        Op::Between => 6,
        Op::NotBetween => 7,
        Op::Duplicate => 8,
        Op::Unique => 9,
        Op::TopElements => 10,
        Op::BottomElements => 11,
        Op::TopPercent => 12,
        Op::BottomPercent => 13,
        Op::AboveAverage => 14,
        Op::BelowAverage => 15,
        Op::AboveEqualAverage => 16,
        Op::BelowEqualAverage => 17,
        Op::Error => 18,
        Op::NoError => 19,
        Op::BeginsWith => 20,
        Op::EndsWith => 21,
        Op::Contains => 22,
        Op::NotContains => 23,
        Op::Expression => 24,
    }
}

/// An entry as the script writes it; the office gives `0` for a formula that the entry does not
/// have, and `formula` writes a formula in the grammar the office shows.
fn entry_text(entry: &ConditionalEntry, formula: fn(&str) -> String) -> String {
    let shown = |text: &str| {
        if text.is_empty() {
            "0".to_owned()
        } else {
            formula(text)
        }
    };
    match entry {
        ConditionalEntry::Condition {
            operator,
            first,
            second,
            ..
        } => format!(
            "0:{}:{}:{}",
            operator_number(*operator),
            shown(first),
            shown(second)
        ),
        ConditionalEntry::DataBar { .. } => "2:::".to_owned(),
        ConditionalEntry::IconSet { .. } => "3:::".to_owned(),
        ConditionalEntry::Date { .. } => "4:::".to_owned(),
        ConditionalEntry::ColorScale(_) => "5:::".to_owned(),
    }
}

fn area((first, last): (CellPos, CellPos)) -> String {
    format!("{},{},{},{}", first.col, first.row, last.col, last.row)
}

/// The date and time of a serial number of the 1900 date system, to the second.
fn date_time(serial: f64) -> String {
    // Rounded to the second, as the office keeps the seconds of a date.
    let seconds = (serial * 86_400.0).round();
    let whole = format!("{seconds:.0}").parse::<i64>().unwrap_or_default();
    let (days, time) = (whole.div_euclid(86_400), whole.rem_euclid(86_400));
    // The civil date of the day `days` after 1899-12-30, by the days from 0000-03-01.
    let shifted = days + 693_899;
    let era = shifted.div_euclid(146_097);
    let day_of_era = shifted.rem_euclid(146_097);
    let year_of_era =
        (day_of_era - day_of_era / 1460 + day_of_era / 36_524 - day_of_era / 146_096) / 365;
    let day_of_year = day_of_era - (365 * year_of_era + year_of_era / 4 - year_of_era / 100);
    let month_index = (5 * day_of_year + 2) / 153;
    let day = day_of_year - (153 * month_index + 2) / 5 + 1;
    let month = if month_index < 10 {
        month_index + 3
    } else {
        month_index - 9
    };
    let year = year_of_era + era * 400 + i64::from(month <= 2);
    format!(
        "{year:04}-{month:02}-{day:02}T{:02}:{:02}:{:02}",
        time / 3600,
        time % 3600 / 60,
        time % 60
    )
}

/// The `external` line of the cell at `pos` of the sheet `index`, when its formula refers to
/// other documents, and its `color` line, when it has a color.
fn documents_and_colors(
    workbook: &Workbook,
    (index, sheet): (usize, &sheetrs_core::SheetView<'_>),
    pos: CellPos,
) -> Vec<String> {
    let CellPos { row, col } = pos;
    let mut lines = Vec::new();
    if let Some(text) = formula_text(sheet, pos) {
        let documents = workbook.external_links_in(text);
        if !documents.is_empty() {
            let mut fields = vec![
                "external".to_owned(),
                index.to_string(),
                row.to_string(),
                col.to_string(),
            ];
            fields.extend(
                documents
                    .iter()
                    .filter_map(|place| workbook.external_links().get(*place))
                    .map(|link| link.target.clone()),
            );
            lines.push(fields.join("\t"));
        }
    }
    let font = workbook.font_color_of(index, pos);
    let back = workbook.background_of(index, pos);
    if font.is_some() || back.is_some() {
        lines.push(format!(
            "color\t{index}\t{row}\t{col}\tfont={}\tback={}",
            font.map_or_else(|| "auto".to_owned(), |color| format!("{:06x}", color.0)),
            back.map_or_else(|| "none".to_owned(), |color| format!("{:06x}", color.0))
        ));
    }
    lines
}

/// The text of the formula of the cell at `pos`, or of the first cell of its shared group.
fn formula_text<'a>(sheet: &sheetrs_core::SheetView<'a>, pos: CellPos) -> Option<&'a str> {
    match sheet.get(pos)?.formula? {
        FormulaRef::Text(text) => Some(text),
        FormulaRef::Shared { index } => match sheet.get(sheet.shared_anchor(index)?)?.formula? {
            FormulaRef::Text(text) => Some(text),
            FormulaRef::Shared { .. } => None,
        },
    }
}

/// `code` as the script writes it: a backslash, a line feed, a carriage return and a tab escaped.
#[must_use]
pub fn escape(code: &str) -> String {
    code.replace('\\', "\\\\")
        .replace('\n', "\\n")
        .replace('\r', "\\r")
        .replace('\t', "\\t")
}

/// The lines that the script writes for `workbook`, as the model holds it, with the formulas of the
/// conditional formats written by `formula` and the code of the modules as the model holds it.
#[must_use]
pub fn lines(workbook: &Workbook, formula: fn(&str) -> String) -> Vec<String> {
    let settings = workbook.settings();
    let update = match settings.link_update {
        LinkUpdate::Never => 0,
        LinkUpdate::OnRequest => 1,
        LinkUpdate::Always => 2,
        LinkUpdate::Global => 3,
    };
    let created = workbook
        .file_properties()
        .created
        .map_or_else(|| "none".to_owned(), date_time);
    let python = |flag: bool| if flag { "True" } else { "False" };
    let mut lines = vec![
        format!(
            "calc\tautomatic={}\titeration={}\tlinks={update}",
            python(settings.calculation != CalculationMode::Manual),
            python(settings.iteration.enabled)
        ),
        format!("created\t{created}"),
    ];
    let shown: Vec<String> = workbook
        .sheets()
        .enumerate()
        .filter(|(_, sheet)| sheet.visibility() == sheetrs_core::Visibility::Visible)
        .map(|(index, _)| index.to_string())
        .collect();
    lines.push(format!(
        "view\tactive={}\tshown={}",
        workbook.active_sheet(),
        shown.join(",")
    ));
    for (index, sheet) in workbook.sheets().enumerate() {
        // The cursor of the office stays at the first cell of a sheet without content.
        let origin = CellPos { row: 0, col: 0 };
        let used = sheet.used_area().unwrap_or((origin, origin));
        lines.push(format!(
            "sheet\t{index}\tprotected={}\tused={}",
            python(sheet.is_protected()),
            area(used)
        ));
        let mut merged: Vec<(CellPos, CellPos)> = sheet
            .merged_areas()
            .iter()
            .copied()
            .filter(|(first, _)| first.row < WINDOW.0 && first.col < WINDOW.1)
            .collect();
        merged.sort_by_key(|(first, _)| (first.row, first.col));
        let mut merged = merged.into_iter().peekable();
        for row in 0..WINDOW.0 {
            for col in 0..WINDOW.1 {
                let pos = CellPos { row, col };
                if let Some(found) = merged.next_if(|(first, _)| *first == pos) {
                    lines.push(format!("merged\t{index}\t{}", area(found)));
                }
                let protection = workbook.protection_of(index, pos);
                if !protection.locked || protection.formula_hidden {
                    lines.push(format!(
                        "cell\t{index}\t{row}\t{col}\tlocked={}\tformula_hidden={}",
                        python(protection.locked),
                        python(protection.formula_hidden)
                    ));
                }
                lines.extend(documents_and_colors(workbook, (index, &sheet), pos));
            }
        }
        for format in sheet.conditional_formats() {
            let ranges: Vec<String> = format.areas.iter().copied().map(area).collect();
            let mut fields = vec!["format".to_owned(), index.to_string(), ranges.join(" ")];
            fields.extend(
                format
                    .entries
                    .iter()
                    .map(|entry| entry_text(entry, formula)),
            );
            lines.push(fields.join("\t"));
        }
    }
    let mut modules: Vec<String> = workbook
        .macro_modules()
        .iter()
        .enumerate()
        .map(|(index, module)| {
            format!(
                "module\t{}\t{}\t{}",
                module.library,
                module.name,
                escape(workbook.macro_code(index).as_deref().unwrap_or("none"))
            )
        })
        .collect();
    modules.sort();
    lines.extend(modules);
    lines
}

/// What the office has of the data of each workbook of `books`, as the lines of the script.
///
/// # Errors
///
/// [`Error::NotInContainer`] outside the container of the project, and the errors of running the
/// script or reading what it wrote.
pub fn dump(books: &[PathBuf]) -> Result<Vec<Vec<String>>, Error> {
    if std::env::var("SHEETRS_ORACLE_RUNNER").as_deref() != Ok("local") {
        return Err(Error::NotInContainer);
    }
    let output = Command::new("python3").arg(SCRIPT).args(books).output()?;
    if !output.status.success() {
        return Err(Error::Script {
            status: output.status,
            stderr: String::from_utf8_lossy(&output.stderr).into_owned(),
        });
    }
    books
        .iter()
        .map(|book| {
            let text = std::fs::read_to_string(Path::new(&format!("{}.lint.tsv", book.display())))?;
            Ok(text.lines().map(str::to_owned).collect())
        })
        .collect()
}

#[cfg(test)]
mod tests {
    use super::date_time;

    #[test]
    fn serials_become_dates() {
        assert_eq!(date_time(0.0), "1899-12-30T00:00:00");
        assert_eq!(date_time(61.0), "1900-03-01T00:00:00");
        assert_eq!(date_time(43_528.5), "2019-03-04T12:00:00");
        assert_eq!(date_time(45_351.0), "2024-02-29T00:00:00");
    }
}
