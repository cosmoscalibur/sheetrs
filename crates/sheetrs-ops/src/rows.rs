//! Hiding and showing rows.

use sheetrs_core::Workbook;

use crate::Error;

/// Hides the rows of `runs`, each as its first row and how many follow, as an attribute of each
/// row that the package keeps.
pub(crate) fn hide_rows(
    workbook: &mut Workbook,
    sheet: &str,
    runs: &[(u32, u32)],
) -> Result<(), Error> {
    set_hidden(workbook, sheet, runs, true)
}

/// Shows the rows of `runs`, each as its first row and how many follow; a row that is not hidden
/// stays as it is.
pub(crate) fn show_rows(
    workbook: &mut Workbook,
    sheet: &str,
    runs: &[(u32, u32)],
) -> Result<(), Error> {
    set_hidden(workbook, sheet, runs, false)
}

fn set_hidden(
    workbook: &mut Workbook,
    sheet: &str,
    runs: &[(u32, u32)],
    hidden: bool,
) -> Result<(), Error> {
    let index = workbook
        .sheets()
        .position(|view| view.name() == sheet)
        .ok_or_else(|| Error::NoSuchSheet(sheet.to_owned()))?;
    let current: Vec<(u32, u32, String)> = workbook
        .sheet(sheet)
        .map(|view| {
            view.row_attributes()
                .map(|(first, last, text)| (first, last, text.to_owned()))
                .collect()
        })
        .unwrap_or_default();
    let attributes = |row: u32| {
        current
            .iter()
            .find(|(first, last, _)| (*first..=*last).contains(&row))
            .map_or("", |(_, _, text)| text.as_str())
    };
    for (first, count) in runs {
        for row in *first..first.saturating_add(*count) {
            let text = attributes(row);
            if !hidden && !is_hidden(text) {
                continue;
            }
            let changed = with_hidden(text, hidden);
            workbook.replace_row_attributes(index, row, &changed)?;
        }
    }
    Ok(())
}

/// Whether the attributes of a row hide it: `hidden` is `1` or `true`.
fn is_hidden(attributes: &str) -> bool {
    attributes
        .find("hidden=\"")
        .map(|at| &attributes[at + "hidden=\"".len()..])
        .and_then(|rest| rest.split('"').next())
        .is_some_and(|value| matches!(value, "1" | "true"))
}

/// The attributes of a row with `hidden` set to `1` or, to show it, `0`.
fn with_hidden(attributes: &str, hidden: bool) -> String {
    let flag = if hidden { '1' } else { '0' };
    match attributes.find("hidden=\"") {
        Some(at) => {
            let value = at + "hidden=\"".len();
            let end = attributes[value..]
                .find('"')
                .map_or(attributes.len(), |found| value + found);
            format!("{}{flag}{}", &attributes[..value], &attributes[end..])
        }
        None if attributes.is_empty() => format!("hidden=\"{flag}\""),
        None => format!("{attributes} hidden=\"{flag}\""),
    }
}

#[cfg(test)]
mod tests {
    use super::{is_hidden, with_hidden};

    #[test]
    fn a_row_is_hidden_whatever_its_attributes_were() {
        assert_eq!(with_hidden("", true), "hidden=\"1\"");
        assert_eq!(with_hidden("ht=\"20\"", true), "ht=\"20\" hidden=\"1\"");
        assert_eq!(
            with_hidden("hidden=\"0\" ht=\"20\"", true),
            "hidden=\"1\" ht=\"20\""
        );
        assert_eq!(
            with_hidden("hidden=\"1\" ht=\"20\"", false),
            "hidden=\"0\" ht=\"20\""
        );
        assert!(is_hidden("hidden=\"true\""));
        assert!(is_hidden("ht=\"2\" hidden=\"1\""));
        assert!(!is_hidden("hidden=\"0\""));
        assert!(!is_hidden(""));
    }
}
