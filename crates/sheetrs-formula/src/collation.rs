//! How texts order: the order of `LibreOffice` for the locales of the tables, which is the root
//! order of the collation of Unicode for the letters of Latin script. Letters order by what they
//! are written from, then by their marks, and then, when case counts, a lower case letter goes
//! before its capital. Spaces and punctuation come before digits and digits before letters.

use std::cmp::Ordering;

use crate::collation_data::MARKED;

/// The punctuation and symbols, in order, which come before the digits.
const SYMBOLS: &str = " _-,;:!?.'\"()[]{}@*/\\&#%`^+<=>|~$\u{20AC}";

/// What a character weighs: the first level, the rank of its mark and whether it is a capital.
struct Weight {
    primary: u32,
    secondary: u8,
    capital: bool,
}

/// The weight of a letter that is written as two (`ß` as `ss`, `æ` as `ae`, `œ` as `oe`).
fn expansion(c: char) -> Option<[char; 2]> {
    Some(match c {
        'ß' | 'ẞ' => ['s', 's'],
        'æ' | 'Æ' => ['a', 'e'],
        'œ' | 'Œ' => ['o', 'e'],
        _ => return None,
    })
}

/// The letter that a letter with a stroke or a missing mark is ordered with, and its rank.
fn stroked(c: char) -> Option<(char, u8)> {
    Some(match c {
        'ø' | 'Ø' => ('o', 200),
        'đ' | 'Đ' => ('d', 200),
        'ð' | 'Ð' => ('d', 201),
        'ħ' | 'Ħ' => ('h', 200),
        'ł' | 'Ł' => ('l', 200),
        'ı' => ('i', 200),
        _ => return None,
    })
}

fn weight(c: char) -> Weight {
    let capital = c.is_uppercase();
    let lower = c.to_lowercase().next().unwrap_or(c);
    let letter = |base: char, secondary: u8| Weight {
        primary: 1000 + u32::from(base) - u32::from('a') + 1,
        secondary,
        capital,
    };
    if lower.is_ascii_lowercase() {
        return letter(lower, 0);
    }
    if lower.is_ascii_digit() {
        return Weight {
            primary: 500 + u32::from(lower) - u32::from('0'),
            secondary: 0,
            capital: false,
        };
    }
    if let Some(at) = SYMBOLS.chars().position(|symbol| symbol == c) {
        return Weight {
            primary: 100 + u32::try_from(at).unwrap_or(0),
            secondary: 0,
            capital: false,
        };
    }
    if let Some((_, base, mark)) = MARKED
        .binary_search_by(|(marked, _, _)| marked.cmp(&lower))
        .ok()
        .map(|at| MARKED[at])
    {
        return letter(base, mark);
    }
    if let Some((base, mark)) = stroked(lower) {
        return letter(base, mark);
    }
    if lower == 'þ' {
        return Weight {
            primary: 1100,
            secondary: 0,
            capital,
        };
    }
    Weight {
        primary: 2000 + u32::from(lower),
        secondary: 0,
        capital,
    }
}

/// The weights of the characters of a text, the letters that are written as two weighing twice.
fn weights(text: &str) -> Vec<Weight> {
    let mut out = Vec::with_capacity(text.len());
    for c in text.chars() {
        if let Some(pair) = expansion(c) {
            let capital = c.is_uppercase();
            out.extend(pair.iter().map(|part| {
                let mut found = weight(*part);
                found.capital = capital;
                found
            }));
        } else {
            out.push(weight(c));
        }
    }
    out
}

/// The first level of an ASCII character, as `weight` gives it.
fn ascii_primary(byte: u8) -> u16 {
    if byte.is_ascii_alphabetic() {
        1000 + u16::from(byte.to_ascii_lowercase() - b'a') + 1
    } else if byte.is_ascii_digit() {
        500 + u16::from(byte - b'0')
    } else {
        match SYMBOLS.bytes().position(|symbol| symbol == byte) {
            Some(at) => 100 + u16::try_from(at).unwrap_or(0),
            None => 2000 + u16::from(byte),
        }
    }
}

/// How two texts of ASCII order, without allocating.
fn compare_ascii(a: &[u8], b: &[u8], sensitive: bool) -> Ordering {
    let primary = a
        .iter()
        .map(|byte| ascii_primary(*byte))
        .cmp(b.iter().map(|byte| ascii_primary(*byte)));
    if primary.is_ne() || !sensitive {
        return primary;
    }
    a.iter()
        .map(u8::is_ascii_uppercase)
        .cmp(b.iter().map(u8::is_ascii_uppercase))
}

/// How two texts order; texts that differ only in case are equal unless `sensitive`, which puts
/// the lower case letter first.
pub(crate) fn compare(a: &str, b: &str, sensitive: bool) -> Ordering {
    if a.is_ascii() && b.is_ascii() {
        return compare_ascii(a.as_bytes(), b.as_bytes(), sensitive);
    }
    let (first, second) = (weights(a), weights(b));
    let primary = first
        .iter()
        .map(|w| w.primary)
        .cmp(second.iter().map(|w| w.primary));
    if primary.is_ne() {
        return primary;
    }
    let secondary = first
        .iter()
        .map(|w| w.secondary)
        .cmp(second.iter().map(|w| w.secondary));
    if secondary.is_ne() || !sensitive {
        return secondary;
    }
    first
        .iter()
        .map(|w| w.capital)
        .cmp(second.iter().map(|w| w.capital))
}
