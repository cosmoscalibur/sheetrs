//! The functions `LibreOffice` knows, as its oracle lists them, with the names it saves them
//! under in XLSX and in ODS.

use std::collections::HashMap;
use std::sync::OnceLock;

/// One line per function: its name in `LibreOffice`, its category, its number of arguments and
/// its names in XLSX and in ODS, separated by tabs. `crates/sheetrs-testkit/oracle/catalog.py`
/// writes it.
const LISTING: &str = include_str!("../data/functions.tsv");

struct Tables {
    /// The name in XLSX, in upper case, to the name in `LibreOffice`.
    from_xlsx: HashMap<String, &'static str>,
    /// The name in ODS, in upper case, to the name in `LibreOffice`.
    from_ods: HashMap<String, &'static str>,
    /// The name in `LibreOffice` to its names in XLSX and in ODS.
    names: HashMap<&'static str, (&'static str, &'static str)>,
}

fn tables() -> &'static Tables {
    static TABLES: OnceLock<Tables> = OnceLock::new();
    TABLES.get_or_init(|| {
        let mut tables = Tables {
            from_xlsx: HashMap::new(),
            from_ods: HashMap::new(),
            names: HashMap::new(),
        };
        for line in LISTING.lines() {
            let fields: Vec<&'static str> = line.split('\t').collect();
            let [internal, _, _, xlsx, ods] = fields.as_slice() else {
                continue;
            };
            // A name that `LibreOffice` saves in lower case is one it has no name for outside
            // itself.
            let saved = |name: &str| {
                let bare = name.replace("_xlfn.", "").replace("_xlws.", "");
                name != "-" && bare == bare.to_ascii_uppercase()
            };
            if saved(xlsx) && saved(ods) {
                tables
                    .from_xlsx
                    .entry(xlsx.to_ascii_uppercase())
                    .or_insert(internal);
                tables
                    .from_ods
                    .entry(ods.to_ascii_uppercase())
                    .or_insert(internal);
                tables.names.insert(internal, (xlsx, ods));
            }
        }
        tables
    })
}

/// The name in `LibreOffice` of the function that XLSX calls `name`, if there is one.
#[must_use]
pub fn from_xlsx(name: &str) -> Option<&'static str> {
    tables().from_xlsx.get(&name.to_ascii_uppercase()).copied()
}

/// The name in `LibreOffice` of the function that ODS calls `name`, if there is one.
#[must_use]
pub fn from_ods(name: &str) -> Option<&'static str> {
    tables().from_ods.get(&name.to_ascii_uppercase()).copied()
}

/// How XLSX writes the function that `LibreOffice` calls `internal`.
#[must_use]
pub fn to_xlsx(internal: &str) -> Option<&'static str> {
    tables().names.get(internal).map(|(xlsx, _)| *xlsx)
}

/// How ODS writes the function that `LibreOffice` calls `internal`.
#[must_use]
pub fn to_ods(internal: &str) -> Option<&'static str> {
    tables().names.get(internal).map(|(_, ods)| *ods)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn names_go_from_one_grammar_to_the_other_through_the_name_in_libreoffice() {
        assert_eq!(from_xlsx("_xlfn.concat"), Some("CONCAT"));
        assert_eq!(to_ods("CONCAT"), Some("COM.MICROSOFT.CONCAT"));
        assert_eq!(from_ods("COM.MICROSOFT.CONCAT"), Some("CONCAT"));
        assert_eq!(from_xlsx("SUM"), Some("SUM"));
        assert_eq!(from_xlsx("NOSUCH"), None);
        assert_eq!(from_xlsx("COL"), None);
    }
}
