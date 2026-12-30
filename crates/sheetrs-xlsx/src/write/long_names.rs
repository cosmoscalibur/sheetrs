//! The sheets with a name of more than 31 UTF-16 units, which is cut for the file as
//! `LibreOffice` cuts it: the sheet is renamed, so the formulas, names and rules of the file read
//! the cut name.

use std::borrow::Cow;
use std::collections::HashSet;

use sheetrs_core::Workbook;
use sheetrs_ops::{Clipboard, Clock, Operation, apply};

/// The most UTF-16 units that the name of a sheet has in XLSX.
const MAX_UNITS: usize = 31;

/// `workbook` with the long names of its sheets cut. A name that the sheet cannot take, as the
/// name of another one in other case, or whose formulas cannot be rewritten, stays long.
pub(super) fn with_cut_names(workbook: &Workbook) -> Cow<'_, Workbook> {
    let names: Vec<String> = workbook
        .sheets()
        .map(|view| view.name().to_owned())
        .collect();
    let renames = cut_names(&names);
    if renames.is_empty() {
        return Cow::Borrowed(workbook);
    }
    let mut cut = workbook.clone();
    let clipboard = Clipboard::new();
    for (sheet, name) in renames {
        let rename = Operation::RenameSheet { sheet, name };
        // A rename that fails leaves the sheet as it was, and the file gets the long name.
        // A rename calculates nothing, so the clock is never read.
        apply(&mut cut, &rename, Clock::Utc, &clipboard).ok();
    }
    Cow::Owned(cut)
}

/// The long names of `names`, each with its cut name: the first 31 units when no sheet of the
/// document has it as it is, else a start of the name followed by `-` and the first free number.
fn cut_names(names: &[String]) -> Vec<(String, String)> {
    let mut used: HashSet<String> = names.iter().cloned().collect();
    let mut renames = Vec::new();
    for name in names {
        if name.encode_utf16().count() <= MAX_UNITS {
            continue;
        }
        let mut cut = prefix(name, MAX_UNITS).to_owned();
        let mut number = 1_u32;
        while used.contains(&cut) {
            let suffix = format!("-{number}");
            cut = format!("{}{suffix}", prefix(name, MAX_UNITS - suffix.len()));
            number += 1;
        }
        used.insert(cut.clone());
        renames.push((name.clone(), cut));
    }
    renames
}

/// The longest start of `name` of at most `units` UTF-16 units.
fn prefix(name: &str, units: usize) -> &str {
    let mut taken = 0;
    let end = name.char_indices().find_map(|(at, c)| {
        taken += c.len_utf16();
        (taken > units).then_some(at)
    });
    &name[..end.unwrap_or(name.len())]
}
