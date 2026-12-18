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
    /// The name in `LibreOffice` to the number of arguments that XLSX needs for a call of it.
    arguments: HashMap<&'static str, usize>,
}

fn tables() -> &'static Tables {
    static TABLES: OnceLock<Tables> = OnceLock::new();
    TABLES.get_or_init(|| {
        let mut tables = Tables {
            from_xlsx: HashMap::new(),
            from_ods: HashMap::new(),
            names: HashMap::new(),
            arguments: HashMap::new(),
        };
        for line in LISTING.lines() {
            let fields: Vec<&'static str> = line.split('\t').collect();
            let [internal, _, arguments, xlsx, ods] = fields.as_slice() else {
                continue;
            };
            // A name that `LibreOffice` saves in lower case is one it has no name for outside
            // itself.
            let saved = |name: &str| {
                let bare = name.replace("_xlfn.", "").replace("_xlws.", "");
                name != "-" && bare == bare.to_ascii_uppercase()
            };
            if saved(xlsx) && saved(ods) {
                // Where several functions share an XLSX name, the one that ODS prefixes with
                // `COM.MICROSOFT.` is what the name is read as, as `LibreOffice` reads it.
                let preferred = ods.starts_with("COM.MICROSOFT.");
                let entry = tables.from_xlsx.entry(xlsx.to_ascii_uppercase());
                match entry {
                    std::collections::hash_map::Entry::Vacant(slot) => {
                        slot.insert(internal);
                    }
                    std::collections::hash_map::Entry::Occupied(mut slot) if preferred => {
                        slot.insert(internal);
                    }
                    std::collections::hash_map::Entry::Occupied(_) => {}
                }
                tables
                    .from_ods
                    .entry(ods.to_ascii_uppercase())
                    .or_insert(internal);
                tables.names.insert(internal, (xlsx, ods));
                if let Ok(arguments) = arguments.parse() {
                    tables.arguments.insert(internal, arguments);
                }
            }
        }
        tables
    })
}

/// The name in `LibreOffice` of the function that XLSX calls `name`, if there is one.
#[must_use]
pub fn from_xlsx(name: &str) -> Option<&'static str> {
    upper(name, |upper| tables().from_xlsx.get(upper).copied())
}

/// The name in `LibreOffice` of the function that ODS calls `name`, if there is one.
#[must_use]
pub fn from_ods(name: &str) -> Option<&'static str> {
    upper(name, |upper| tables().from_ods.get(upper).copied())
}

/// Gives `look` the name in upper case, which is built on the stack when it is short.
fn upper<T>(name: &str, look: impl FnOnce(&str) -> Option<T>) -> Option<T> {
    const SHORT: usize = 48;
    let bytes = name.as_bytes();
    if bytes.len() <= SHORT {
        let mut buffer = [0_u8; SHORT];
        let upper = &mut buffer[..bytes.len()];
        upper.copy_from_slice(bytes);
        upper.make_ascii_uppercase();
        // Making ASCII letters upper case leaves valid UTF-8 as it was.
        return look(std::str::from_utf8(upper).ok()?);
    }
    look(&name.to_ascii_uppercase())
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

/// The number of arguments that XLSX needs for a call of the function that `LibreOffice` calls
/// `internal`.
#[must_use]
pub fn arguments_needed(internal: &str) -> Option<usize> {
    tables().arguments.get(internal).copied()
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_function_added_after_the_format_is_read_with_its_prefix_in_xlsx() {
        assert_eq!(from_xlsx("_xlfn.concat"), Some("CONCAT"));
    }

    #[test]
    fn a_function_added_after_the_format_is_written_with_its_prefix_in_ods() {
        assert_eq!(to_ods("CONCAT"), Some("COM.MICROSOFT.CONCAT"));
    }

    #[test]
    fn a_function_added_after_the_format_is_read_with_its_prefix_in_ods() {
        assert_eq!(from_ods("COM.MICROSOFT.CONCAT"), Some("CONCAT"));
    }

    #[test]
    fn a_function_of_the_first_version_is_written_as_it_is_in_xlsx() {
        assert_eq!(from_xlsx("SUM"), Some("SUM"));
    }

    #[test]
    fn a_name_that_is_no_function_has_no_translation() {
        assert_eq!(from_xlsx("NOSUCH"), None);
        assert_eq!(from_xlsx("COL"), None);
    }
}
