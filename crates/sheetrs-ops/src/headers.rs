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

/// `columns` with the name `texts` gives to each that has one. From the first column on, one
/// that has the name of a column before it gets the first number that makes a free name, as the
/// office names it.
fn renamed(columns: &[String], texts: &[Option<&str>]) -> Vec<String> {
    let mut names: Vec<String> = Vec::with_capacity(columns.len());
    for (at, column) in columns.iter().enumerate() {
        let base = texts.get(at).copied().flatten().unwrap_or(column);
        let taken = |name: &str| names.iter().any(|held| is_same_name(held, name));
        let mut name = base.to_owned();
        let mut number = 1_u32;
        while taken(&name) {
            number += 1;
            name = format!("{base}{number}");
        }
        names.push(name);
    }
    names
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
    let renames: Vec<Rename> = read(workbook)
        .iter()
        .filter_map(|now| {
            let old = before
                .iter()
                .find(|old| old.sheet == now.sheet && old.table == now.table)?;
            rename_of(workbook, now, old)
        })
        .collect();
    let Some(first) = renames.first() else {
        return Ok(done);
    };
    // The formulas of the workbook are read once for all the tables.
    let changes: Vec<(&str, &str, &str)> = renames
        .iter()
        .flat_map(|rename| {
            let table = rename.table.as_str();
            rename
                .changes
                .iter()
                .map(move |(old, new)| (table, old.as_str(), new.as_str()))
        })
        .collect();
    lines::rename_columns(workbook, first.sheet, &changes)?;
    for rename in &renames {
        apply(workbook, rename);
    }
    Ok(done)
}

/// The columns of a table that get other names.
struct Rename {
    sheet: usize,
    table: String,
    /// The names of all its columns, as they are left.
    names: Vec<String>,
    /// Each name that changes, as the one the column had and the one it gets.
    changes: Vec<(String, String)>,
}

fn rename_of(workbook: &Workbook, now: &Header, old: &Header) -> Option<Rename> {
    // Only the header cells that the operation wrote name their columns.
    let texts: Vec<Option<&str>> = now
        .texts
        .iter()
        .zip(&old.texts)
        .map(|(new, old)| new.as_deref().filter(|_| new != old))
        .collect();
    if texts.iter().all(Option::is_none) {
        return None;
    }
    let columns = &workbook
        .sheets()
        .nth(now.sheet)?
        .named_tables()
        .iter()
        .find(|table| table.name == now.table)?
        .columns;
    let names = renamed(columns, &texts);
    let changes: Vec<(String, String)> = columns
        .iter()
        .zip(&names)
        .filter(|(old, new)| old != new)
        .map(|(old, new)| (old.clone(), new.clone()))
        .collect();
    (!changes.is_empty()).then(|| Rename {
        sheet: now.sheet,
        table: now.table.clone(),
        names,
        changes,
    })
}

/// Gives the table of `rename` the names of its columns, in the model and in its part.
fn apply(workbook: &mut Workbook, rename: &Rename) {
    let Some(view) = workbook.sheets().nth(rename.sheet) else {
        return;
    };
    let tables: Vec<String> = view
        .named_tables()
        .iter()
        .map(|table| table.name.clone())
        .collect();
    // Each table is taken and put back in turn, so that they stay in their order.
    for name in tables {
        if let Some(mut found) = workbook.take_table(rename.sheet, &name) {
            if name == rename.table {
                found.columns.clone_from(&rename.names);
            }
            workbook.add_table(rename.sheet, found);
        }
    }
    tables::name_columns(workbook, rename.sheet, &rename.table, &rename.names);
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_column_with_the_name_of_one_before_it_is_numbered_as_the_oracle_numbers_it() {
        let columns = |names: &[&str]| {
            names
                .iter()
                .map(|&name| name.to_owned())
                .collect::<Vec<_>>()
        };
        let two = columns(&["aa", "bb"]);
        assert_eq!(renamed(&two, &[Some("bb"), None]), ["bb", "bb2"]);
        assert_eq!(renamed(&two, &[None, Some("aa")]), ["aa", "aa2"]);
        let three = columns(&["aa", "bb", "bb2"]);
        assert_eq!(
            renamed(&three, &[Some("bb"), None, None]),
            ["bb", "bb2", "bb22"]
        );
    }
}
