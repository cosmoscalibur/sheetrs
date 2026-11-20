//! `ASC` and `JIS`: the conversion of the characters between their full width and half width forms.

use std::collections::HashMap;
use std::sync::OnceLock;

use super::{Args, Operand, Run, error, string, text};

const LISTING: &str = include_str!("../../data/widths.tsv");

/// The number of arguments and the calculation of the function called `name`, when it is one of
/// these functions.
pub(super) fn find(name: &str) -> Option<(usize, usize, Run)> {
    Some(match name {
        "ASC" => (1, 1, |a| convert(a, false)),
        "JIS" => (1, 1, |a| convert(a, true)),
        _ => return None,
    })
}

/// The conversions of the listing: for `ASC`, for `JIS`, and the pairs that `JIS` joins.
struct Conversions {
    narrow: HashMap<char, String>,
    wide: HashMap<char, String>,
    joined: HashMap<(char, char), String>,
}

fn chars_of(codes: &str) -> String {
    codes
        .split(' ')
        .filter_map(|code| u32::from_str_radix(code, 16).ok().and_then(char::from_u32))
        .collect()
}

fn conversions() -> &'static Conversions {
    static CELL: OnceLock<Conversions> = OnceLock::new();
    CELL.get_or_init(|| {
        let mut table = Conversions {
            narrow: HashMap::new(),
            wide: HashMap::new(),
            joined: HashMap::new(),
        };
        for line in LISTING.lines().filter(|l| !l.starts_with('#')) {
            let fields: Vec<&str> = line.split('\t').collect();
            let code = |field: &str| u32::from_str_radix(field, 16).ok().and_then(char::from_u32);
            match fields.as_slice() {
                ["A", from, to] => {
                    if let Some(c) = code(from) {
                        table.narrow.insert(c, chars_of(to));
                    }
                }
                ["J", from, to] => {
                    if let Some(c) = code(from) {
                        table.wide.insert(c, chars_of(to));
                    }
                }
                ["P", from, mark, to] => {
                    if let (Some(a), Some(b)) = (code(from), code(mark)) {
                        table.joined.insert((a, b), chars_of(to));
                    }
                }
                _ => {}
            }
        }
        table
    })
}

fn convert(args: &mut Args<'_, '_>, wide: bool) -> Operand {
    let source = match text(args, 0) {
        Ok(source) => source,
        Err(kind) => return error(kind),
    };
    let table = conversions();
    let chars: Vec<char> = source.chars().collect();
    let mut out = String::with_capacity(source.len());
    let mut at = 0;
    while at < chars.len() {
        let c = chars[at];
        if wide
            && let Some(next) = chars.get(at + 1)
            && let Some(joined) = table.joined.get(&(c, *next))
        {
            out.push_str(joined);
            at += 2;
            continue;
        }
        let map = if wide { &table.wide } else { &table.narrow };
        match map.get(&c) {
            Some(converted) => out.push_str(converted),
            None => out.push(c),
        }
        at += 1;
    }
    string(out)
}
