//! The names of the columns of a table follow the texts of its header cells: an operation that
//! writes another text in one renames the column, and the structured references that read it.

use sheetrs_core::{CellPos, ValueRef, Workbook, is_same_name};

use crate::Error;
use crate::{lines, tables};

/// The header cells of a table: the sheet, the name of the table and the text of each cell.
struct Header {
    sheet: usize,
    table: String,
    texts: Vec<Option<String>>,
}

fn read(workbook: &Workbook) -> Vec<Header> {
    let mut headers = Vec::new();
    for (sheet, view) in workbook.sheets().enumerate() {
        for table in view.named_tables().iter().filter(|table| table.header) {
            let (first, last) = table.area;
            let texts = (first.col..=last.col)
                .map(|col| {
                    let cell = view.get(CellPos {
                        row: first.row,
                        col,
                    })?;
                    match cell.value {
                        ValueRef::Text(text) if !text.is_empty() => Some(text.to_owned()),
                        _ => None,
                    }
                })
                .collect();
            headers.push(Header {
                sheet,
                table: table.name.clone(),
                texts,
            });
        }
    }
    headers
}

/// `columns` with the name `texts` gives to each that has one; a column that keeps its name and
/// has that of another gets the first number that no column has, as the office names it.
fn renamed(columns: &[String], texts: &[Option<&str>]) -> Vec<String> {
    let mut names: Vec<Option<String>> = vec![None; columns.len()];
    let given = |names: &[Option<String>], name: &str| {
        names.iter().flatten().any(|held| is_same_name(held, name))
    };
    let edited = (0..columns.len()).filter(|&at| texts.get(at).copied().flatten().is_some());
    let kept = (0..columns.len()).filter(|&at| texts.get(at).copied().flatten().is_none());
    for at in edited.chain(kept) {
        let base = texts
            .get(at)
            .copied()
            .flatten()
            .map_or_else(|| columns[at].clone(), str::to_owned);
        let mut name = base.clone();
        let mut number = 1_u32;
        while given(&names, &name) {
            number += 1;
            name = format!("{base}{number}");
        }
        names[at] = Some(name);
    }
    names.into_iter().flatten().collect()
}

/// Runs `operation`, and renames the columns of the tables whose header cells it gave another
/// text.
pub(crate) fn follow<T>(
    workbook: &mut Workbook,
    operation: impl FnOnce(&mut Workbook) -> Result<T, Error>,
) -> Result<T, Error> {
    let before = read(workbook);
    let done = operation(workbook)?;
    if before.is_empty() {
        return Ok(done);
    }
    for now in read(workbook) {
        let Some(old) = before
            .iter()
            .find(|old| old.sheet == now.sheet && old.table == now.table)
        else {
            continue;
        };
        // Only the header cells that the operation wrote name their columns.
        let texts: Vec<Option<&str>> = now
            .texts
            .iter()
            .zip(&old.texts)
            .map(|(new, old)| new.as_deref().filter(|_| new != old))
            .collect();
        if texts.iter().any(Option::is_some) {
            rename(workbook, now.sheet, &now.table, &texts)?;
        }
    }
    Ok(done)
}

fn rename(
    workbook: &mut Workbook,
    sheet: usize,
    table: &str,
    texts: &[Option<&str>],
) -> Result<(), Error> {
    let Some(view) = workbook.sheets().nth(sheet) else {
        return Ok(());
    };
    let tables: Vec<String> = view
        .named_tables()
        .iter()
        .map(|table| table.name.clone())
        .collect();
    let Some(columns) = view
        .named_tables()
        .iter()
        .find(|found| found.name == table)
        .map(|found| found.columns.clone())
    else {
        return Ok(());
    };
    let names = renamed(&columns, texts);
    let changes: Vec<(String, String)> = columns
        .iter()
        .zip(&names)
        .filter(|(old, new)| old != new)
        .map(|(old, new)| (old.clone(), new.clone()))
        .collect();
    if changes.is_empty() {
        return Ok(());
    }
    lines::rename_columns(workbook, sheet, table, &changes)?;
    // Each table is taken and put back in turn, so that they stay in their order.
    for name in tables {
        if let Some(mut found) = workbook.take_table(sheet, &name) {
            if name == table {
                found.columns.clone_from(&names);
            }
            workbook.add_table(sheet, found);
        }
    }
    tables::name_columns(workbook, sheet, table, &names);
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_header_that_takes_the_name_of_another_column_leaves_that_one_numbered() {
        let columns = ["aa".to_owned(), "bb".to_owned()];
        assert_eq!(renamed(&columns, &[Some("bb"), None]), ["bb", "bb2"]);
    }
}
