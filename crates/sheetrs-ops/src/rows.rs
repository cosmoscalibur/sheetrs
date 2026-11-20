//! Hiding rows.

use sheetrs_core::Workbook;

use crate::Error;

/// Hides the rows of `runs`, each as its first row and how many follow, as an attribute of each
/// row that the package keeps.
pub(crate) fn hide_rows(
    workbook: &mut Workbook,
    sheet: &str,
    runs: &[(u32, u32)],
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
            let hidden = with_hidden(attributes(row));
            workbook.replace_row_attributes(index, row, &hidden)?;
        }
    }
    Ok(())
}

/// The attributes of a row with `hidden="1"`.
fn with_hidden(attributes: &str) -> String {
    match attributes.find("hidden=\"") {
        Some(at) => {
            let value = at + "hidden=\"".len();
            let end = attributes[value..]
                .find('"')
                .map_or(attributes.len(), |found| value + found);
            format!("{}1{}", &attributes[..value], &attributes[end..])
        }
        None if attributes.is_empty() => "hidden=\"1\"".to_owned(),
        None => format!("{attributes} hidden=\"1\""),
    }
}

#[cfg(test)]
mod tests {
    use super::with_hidden;

    #[test]
    fn a_row_is_hidden_whatever_its_attributes_were() {
        assert_eq!(with_hidden(""), "hidden=\"1\"");
        assert_eq!(with_hidden("ht=\"20\""), "ht=\"20\" hidden=\"1\"");
        assert_eq!(
            with_hidden("hidden=\"0\" ht=\"20\""),
            "hidden=\"1\" ht=\"20\""
        );
    }
}
