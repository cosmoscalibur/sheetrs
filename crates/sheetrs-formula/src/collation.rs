//! How texts order: the collation of `LibreOffice` for the locale of the calculation. A text is a
//! sequence of weights of three levels, and texts are compared by the first level of every
//! character (the base letter), then by the second (the marks) and then, when case counts, by the
//! third. A letter written as two weighs
//! twice, and a letter of a locale that sorts as one of its own (`ch` in Czech, `ñ` in Spanish) has
//! a weight of its own. A letter followed by the marks that make one character with it is that
//! character. The tables are in `collation_data.rs`.

use std::cmp::Ordering;

use crate::collation_data::{ASCII, COMMON, COMPOSITIONS, EXPANSIONS, Entry, Order, ROOT};

/// What a character weighs: a first level that is 0 for a mark, a second and a third. Characters that
/// share a first level are told apart by `minor`, the code point of an ideograph.
#[derive(Clone, Copy)]
struct Weight {
    primary: u32,
    minor: u32,
    secondary: u32,
    tertiary: u8,
}

/// The first level of a character that no table holds, which sorts after all that they hold.
const UNLISTED: u32 = 0x4000_0000;

fn entry_of(table: &[Entry], c: char) -> Option<Weight> {
    table
        .binary_search_by(|(listed, ..)| listed.cmp(&c))
        .ok()
        .map(|at| Weight {
            primary: table[at].1,
            minor: 0,
            secondary: table[at].2,
            tertiary: table[at].3,
        })
}

/// The expansion of a character, if the locale sorts it as other characters.
fn expansion_of(order: &Order, c: char) -> Option<(&'static str, u8, u8)> {
    let find = |table: &'static [(char, &'static str, u8, u8)]| {
        table
            .binary_search_by(|(listed, ..)| listed.cmp(&c))
            .ok()
            .map(|at| (table[at].1, table[at].2, table[at].3))
    };
    find(order.expansions).or_else(|| find(EXPANSIONS))
}

/// The weights of a character: its own where the order lists it, or those of the characters it is written with.
fn push_character(order: &Order, c: char, out: &mut Vec<Weight>) {
    if let Some(weight) = entry_of(order.patch, c) {
        out.push(weight);
        return;
    }
    if let Some((parts, secondary, tertiary)) = expansion_of(order, c) {
        let start = out.len();
        for part in parts.chars() {
            push_character(order, part, out);
        }
        if let Some(first) = out.get_mut(start) {
            first.secondary += u32::from(secondary);
            first.tertiary += tertiary + u8::from(c.is_uppercase());
        }
        return;
    }
    if let Some(weight) = entry_of(ROOT, c) {
        out.push(weight);
        return;
    }
    if let Some(jamo) = hangul(c) {
        for part in jamo.into_iter().flatten() {
            push_character(order, part, out);
        }
        return;
    }
    let ideograph = matches!(u32::from(c), 0x3400..=0x4DBF | 0x4E00..=0x9FFF | 0xF900..=0xFAFF);
    out.push(Weight {
        primary: if ideograph && order.ideographs != 0 {
            order.ideographs
        } else {
            UNLISTED
        },
        minor: u32::from(c),
        secondary: COMMON,
        tertiary: u8::from(c.is_uppercase()),
    });
}

/// The jamo that a syllable of Hangul is written with: a leading consonant, a vowel and, when it has one,
/// a trailing consonant.
fn hangul(c: char) -> Option<[Option<char>; 3]> {
    const FIRST: u32 = 0xAC00;
    const VOWELS: u32 = 21;
    const TRAILS: u32 = 28;
    let offset = u32::from(c).checked_sub(FIRST)?;
    if offset >= 19 * VOWELS * TRAILS {
        return None;
    }
    let (lead, vowel, trail) = (
        offset / (VOWELS * TRAILS),
        offset % (VOWELS * TRAILS) / TRAILS,
        offset % TRAILS,
    );
    Some([
        char::from_u32(0x1100 + lead),
        char::from_u32(0x1161 + vowel),
        (trail > 0)
            .then(|| char::from_u32(0x11A7 + trail))
            .flatten(),
    ])
}

/// A character joined with the marks that follow it that make one character with it, and how many
/// characters that took.
fn composed(characters: &[char], at: usize) -> (char, usize) {
    let (mut c, mut used) = (characters[at], 1);
    while let Some(mark) = characters.get(at + used) {
        let Ok(found) =
            COMPOSITIONS.binary_search_by(|(first, next, _)| (*first, *next).cmp(&(c, *mark)))
        else {
            break;
        };
        c = COMPOSITIONS[found].2;
        used += 1;
    }
    (c, used)
}

/// The weights of a text: a run of letters that the order sorts as one letter is one weight.
fn weights(text: &str, order: &Order) -> Vec<Weight> {
    let characters: Vec<char> = text.chars().collect();
    let mut out = Vec::with_capacity(characters.len());
    let mut at = 0;
    while at < characters.len() {
        // The longest contraction that begins here, written in any case.
        let found = order
            .contractions
            .iter()
            .filter(|(letters, ..)| {
                let length = letters.len();
                characters.len() - at >= length
                    && letters
                        .chars()
                        .zip(&characters[at..])
                        .all(|(letter, c)| c.to_lowercase().next() == Some(letter))
            })
            .max_by_key(|(letters, ..)| letters.len());
        if let Some((letters, primary, secondary, tertiary)) = found {
            let capitals = characters[at..at + letters.len()]
                .iter()
                .filter(|c| c.is_uppercase())
                .count();
            out.push(Weight {
                primary: *primary,
                minor: 0,
                secondary: *secondary,
                tertiary: tertiary + u8::try_from(capitals).unwrap_or(u8::MAX),
            });
            at += letters.len();
        } else {
            let (c, used) = composed(&characters, at);
            push_character(order, c, &mut out);
            at += used;
        }
    }
    // A character that counts at no level (a space that the locale ignores) is not in the text.
    out.retain(|w| w.primary != 0 || w.secondary != 0);
    out
}

/// How two texts of ASCII order, without allocating: the weights of the ASCII characters of the root.
fn compare_ascii(a: &[u8], b: &[u8], sensitive: bool) -> Ordering {
    let primary = a
        .iter()
        .map(|byte| ASCII[usize::from(*byte)].0)
        .cmp(b.iter().map(|byte| ASCII[usize::from(*byte)].0));
    if primary.is_ne() || !sensitive {
        return primary;
    }
    a.iter()
        .map(|byte| ASCII[usize::from(*byte)].1)
        .cmp(b.iter().map(|byte| ASCII[usize::from(*byte)].1))
}

/// How two texts order in the locale of the calculation. Without `sensitive` the texts are compared by
/// the first two levels, so that texts that differ only in case (or in the width or the shape of a letter)
/// are equal; `sensitive` compares the third level too.
pub(crate) fn compare(a: &str, b: &str, sensitive: bool) -> Ordering {
    let order = crate::locale_scope::order();
    if order.ascii && a.is_ascii() && b.is_ascii() {
        return compare_ascii(a.as_bytes(), b.as_bytes(), sensitive);
    }
    let (first, second) = (weights(a, order), weights(b, order));
    let primary = first
        .iter()
        .filter(|w| w.primary != 0)
        .map(|w| (w.primary, w.minor))
        .cmp(
            second
                .iter()
                .filter(|w| w.primary != 0)
                .map(|w| (w.primary, w.minor)),
        );
    if primary.is_ne() {
        return primary;
    }
    let secondary = if order.backward {
        first
            .iter()
            .rev()
            .map(|w| w.secondary)
            .cmp(second.iter().rev().map(|w| w.secondary))
    } else {
        first
            .iter()
            .map(|w| w.secondary)
            .cmp(second.iter().map(|w| w.secondary))
    };
    if secondary.is_ne() || !sensitive {
        return secondary;
    }
    first
        .iter()
        .map(|w| w.tertiary)
        .cmp(second.iter().map(|w| w.tertiary))
}
