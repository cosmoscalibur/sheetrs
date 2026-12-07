//! How texts order: the collation of `LibreOffice` for the locale of the calculation. A text is a
//! sequence of weights of three levels, and texts are compared by the first level of every
//! character (the base letter), then by the second (the marks) and then, when case counts, by the
//! third. A letter written as two weighs
//! twice, and a letter of a locale that sorts as one of its own (`ch` in Czech, `ñ` in Spanish) has
//! a weight of its own. A letter followed by the marks that make one character with it is that
//! character. The tables are in `collation_data.rs`: the order of each locale is a sequence of characters
//! with the relation of each to the one before, which the first text that needs it numbers.

use std::cmp::Ordering;
use std::sync::OnceLock;

use crate::collation_data::{
    ASCII, COMMON, COMPOSITIONS, CONTRACTION_BASE, COPY, EXPANSION_PARTS, EXPANSIONS, Expansion,
    IDEOGRAPH_NUMBERS_LENGTHS, IDEOGRAPH_NUMBERS_STARTS, IDEOGRAPH_ORDERS, IDEOGRAPH_RANGES,
    IDEOGRAPHS, IdeographOrder, Order, RELATION_SHIFT, ROOT_ITEMS, ROOT_RELATIONS, SPACING,
    SPACING_S,
};

/// A character with its first level, its second level and its third level.
type Entry = (char, u32, u32, u8);

/// The weights of an order, numbered from its sequence.
pub(crate) struct Compiled {
    /// The characters of the order, by character.
    characters: Vec<Entry>,
    /// The letters that are one letter of their own, as characters, with their weights.
    contractions: Vec<(Vec<char>, u32, u32, u8)>,
    /// The characters that a contraction begins with.
    starts: Vec<char>,
    /// The entries of the ASCII characters, by character, for the texts that are mostly ASCII.
    ascii: Box<[Option<Entry>; 128]>,
    /// The first level of the ideographs; 0 when they follow every letter.
    ideographs: u32,
    /// The rank of each place of the root order of the ideographs in the order of the locale, made when an
    /// ideograph is first weighed.
    ranks: OnceLock<Vec<u16>>,
}

/// The syllables of Hangul, numbered from the code point `0xAC00`.
const SYLLABLES: usize = 0xD7A4 - 0xAC00;

/// The rank that the order of ideographs of `order` gives to the place `place`.
fn rank_of(order: &Order, compiled: &Compiled, place: usize) -> u32 {
    let ranks = compiled
        .ranks
        .get_or_init(|| ranks_of(&IDEOGRAPH_ORDERS[order.ideographs]));
    u32::from(ranks[place])
}

/// The number of an ideograph among the ideographs, which are numbered in the order of their ranges.
fn ideograph_number(c: char) -> Option<usize> {
    let c = u32::from(c);
    let mut before = 0;
    for (low, high) in IDEOGRAPH_RANGES {
        if (low..=high).contains(&c) {
            return Some(before + usize::try_from(c - low).ok()?);
        }
        before += usize::try_from(high - low + 1).ok()?;
    }
    None
}

/// The place that the root order of the ideographs gives to each ideograph, by number.
fn root_places() -> &'static [u16] {
    static PLACES: OnceLock<Vec<u16>> = OnceLock::new();
    PLACES.get_or_init(|| {
        let count = IDEOGRAPH_RANGES
            .iter()
            .map(|(low, high)| usize::try_from(high - low + 1).unwrap_or(0))
            .sum();
        let mut places = vec![0; count];
        let mut place = 0_u16;
        for (start, length) in IDEOGRAPH_NUMBERS_STARTS
            .iter()
            .zip(IDEOGRAPH_NUMBERS_LENGTHS)
        {
            for slot in places
                .iter_mut()
                .skip(usize::from(*start))
                .take(usize::from(length))
            {
                *slot = place;
                place += 1;
            }
        }
        places
    })
}

/// The rank that an order of ideographs gives to each place of the root's: ideographs that it does not tell apart
/// have the same rank.
fn ranks_of(order: &IdeographOrder) -> Vec<u16> {
    let mut ranks = vec![0; root_places().len() + if order.syllables { SYLLABLES } else { 0 }];
    let mut ties = order.ties.iter().peekable();
    let (mut rank, mut position) = (0_u16, 0_u16);
    for (start, length) in order.starts.iter().zip(order.lengths) {
        for slot in ranks
            .iter_mut()
            .skip(usize::from(*start))
            .take(usize::from(*length))
        {
            if ties.next_if(|tie| **tie == position).is_none() && position > 0 {
                rank += 1;
            }
            *slot = rank;
            position += 1;
        }
    }
    ranks
}

/// The bits of a word of the edits that hold a character, or the length of a copy.
const CODE_MASK: u32 = (1 << RELATION_SHIFT) - 1;

/// The sequence of an order made into weights: the nth class of first level is `n * SPACING`, the nth second level
/// inside it `(n + 1) * SPACING_S` (the characters that have no first level, which go after the second level of every
/// letter), and the third level counts the changes of case.
fn compile(order: &'static Order) -> Compiled {
    let mut characters: Vec<Entry> =
        Vec::with_capacity(ROOT_ITEMS.len() + order.contractions.len());
    let mut contractions: Vec<(Vec<char>, u32, u32, u8)> =
        Vec::with_capacity(order.contractions.len());
    let mut ideographs = 0;
    let (mut level, mut group, mut tertiary, mut marks) = (0_u32, 0_u32, 0_u8, false);
    let mut place = |code: u32, relation: u32| {
        match relation {
            0 | 1 => {
                marks = relation == 1;
                level += u32::from(!marks);
                group = 0;
                tertiary = 0;
            }
            2 => {
                group += 1;
                tertiary = 0;
            }
            3 => tertiary += 1,
            _ => {}
        }
        let primary = if marks { 0 } else { level * SPACING };
        let secondary = (group + 1 + u32::from(marks)) * SPACING_S;
        if code >= CONTRACTION_BASE {
            let letters = order.contractions[(code - CONTRACTION_BASE) as usize];
            contractions.push((letters.chars().collect(), primary, secondary, tertiary));
        } else if code == IDEOGRAPHS {
            ideographs = primary;
        } else if let Some(c) = char::from_u32(code) {
            characters.push((c, primary, secondary, tertiary));
        }
    };
    let mut at = 0;
    while at < order.edits.len() {
        let word = order.edits[at];
        let relation = (word >> RELATION_SHIFT) & 0b111;
        if word & COPY == 0 {
            place(word & CODE_MASK, relation);
            at += 1;
        } else {
            let start = order.edits[at + 1] as usize;
            let length = (word & CODE_MASK) as usize;
            place(u32::from(ROOT_ITEMS[start]), relation);
            for next in start + 1..start + length {
                place(u32::from(ROOT_ITEMS[next]), u32::from(ROOT_RELATIONS[next]));
            }
            at += 2;
        }
    }
    characters.sort_unstable_by_key(|entry| entry.0);
    for listed in order.empty {
        let c = char::from_u32(u32::from(*listed));
        if let Some(at) = c.and_then(|c| characters.binary_search_by_key(&c, |entry| entry.0).ok())
        {
            characters[at] = (characters[at].0, 0, 0, 0);
        }
    }
    let mut starts: Vec<char> = contractions
        .iter()
        .filter_map(|(letters, ..)| letters.first().copied())
        .collect();
    starts.sort_unstable();
    starts.dedup();
    let ascii = Box::new(std::array::from_fn(|byte| {
        let c = char::from(u8::try_from(byte).unwrap_or(0));
        characters
            .binary_search_by_key(&c, |entry| entry.0)
            .ok()
            .map(|at| characters[at])
    }));
    Compiled {
        characters,
        contractions,
        starts,
        ascii,
        ideographs,
        ranks: OnceLock::new(),
    }
}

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

/// The expansion of a character, if it is sorted as other characters: the parts, and the second and third levels
/// that tell the character from them. The locale's own expansions go before the root's.
fn expansion_of(order: &Order, c: char) -> Option<(&'static str, u8, u8)> {
    let key = u16::try_from(u32::from(c)).ok()?;
    let find = |table: &'static [Expansion]| {
        let found = table
            .binary_search_by(|(listed, ..)| listed.cmp(&key))
            .ok()?;
        let (_, start, length, secondary, tertiary) = table[found];
        let start = usize::from(start);
        let parts = EXPANSION_PARTS.get(start..start + usize::from(length))?;
        Some((parts, secondary, tertiary))
    };
    find(order.expansions).or_else(|| find(EXPANSIONS))
}

/// The weights of a character: its own where the order lists it, or those of the characters it is written with.
fn push_character(order: &Order, compiled: &Compiled, c: char, out: &mut Vec<Weight>) {
    let listed = if c.is_ascii() {
        compiled.ascii[usize::from(u8::try_from(u32::from(c)).unwrap_or(0))].map(
            |(_, primary, secondary, tertiary)| Weight {
                primary,
                minor: 0,
                secondary,
                tertiary,
            },
        )
    } else {
        entry_of(&compiled.characters, c)
    };
    if let Some(weight) = listed {
        out.push(weight);
        return;
    }
    if let Some((parts, secondary, tertiary)) = expansion_of(order, c) {
        let start = out.len();
        let parts: Vec<char> = parts.chars().collect();
        push_run(order, compiled, &parts, false, out);
        if let Some(first) = out.get_mut(start) {
            first.secondary += u32::from(secondary);
            first.tertiary += tertiary + u8::from(capital_counts(order, c.is_uppercase()));
        }
        return;
    }
    if IDEOGRAPH_ORDERS[order.ideographs].syllables
        && compiled.ideographs != 0
        && let Some(syllable) = u32::from(c)
            .checked_sub(0xAC00)
            .and_then(|at| usize::try_from(at).ok())
            .filter(|at| *at < SYLLABLES)
    {
        out.push(Weight {
            primary: compiled.ideographs,
            minor: rank_of(order, compiled, root_places().len() + syllable),
            secondary: COMMON,
            tertiary: 0,
        });
        return;
    }
    if let Some(jamo) = hangul(c) {
        for part in jamo.into_iter().flatten() {
            push_character(order, compiled, part, out);
        }
        return;
    }
    let number = ideograph_number(c);
    out.push(Weight {
        primary: if number.is_some() && compiled.ideographs != 0 {
            compiled.ideographs
        } else {
            UNLISTED
        },
        minor: number.map_or(u32::from(c), |number| {
            rank_of(order, compiled, usize::from(root_places()[number]))
        }),
        secondary: COMMON,
        tertiary: u8::from(capital_counts(order, c.is_uppercase())),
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
    // The marks are not ASCII.
    while let Some(mark) = characters.get(at + used).filter(|mark| !mark.is_ascii()) {
        let key = (u32::from(c), u32::from(*mark));
        let found = COMPOSITIONS
            .binary_search_by(|(first, next, _)| (u32::from(*first), u32::from(*next)).cmp(&key));
        let Some(joined) = found
            .ok()
            .and_then(|found| char::from_u32(u32::from(COMPOSITIONS[found].2)))
        else {
            break;
        };
        c = joined;
        used += 1;
    }
    (c, used)
}

/// The characters and the weights of the texts that are being compared, kept for the next comparison so that none
/// allocates.
#[derive(Default)]
struct Scratch {
    characters: Vec<char>,
    first: Vec<Weight>,
    second: Vec<Weight>,
}

thread_local! {
    static SCRATCH: std::cell::RefCell<Scratch> = std::cell::RefCell::default();
}

/// Writes the weights of a text into `out`: a run of letters that the order sorts as one letter is one weight.
fn weights_into(
    text: &str,
    order: &Order,
    compiled: &Compiled,
    characters: &mut Vec<char>,
    out: &mut Vec<Weight>,
) {
    characters.clear();
    characters.extend(text.chars());
    out.clear();
    push_run(order, compiled, characters, true, out);
    // A character that counts at no level (a space that the locale ignores) is not in the text.
    out.retain(|w| w.primary != 0 || w.secondary != 0);
}

/// Whether a capital letter adds to the third level of what it is written in: not where capitals sort first.
fn capital_counts(order: &Order, capital: bool) -> bool {
    capital != order.upper_first
}

/// Pushes the weights of the characters of a text. The marks that follow a letter are one character with it when
/// `compose` (a text) and are weighed apart when not (the parts of an expansion, which the root writes as the letter
/// and the mark that the locale has not tailored).
fn push_run(
    order: &Order,
    compiled: &Compiled,
    characters: &[char],
    compose: bool,
    out: &mut Vec<Weight>,
) {
    let mut at = 0;
    while at < characters.len() {
        // The longest contraction that begins here: the orders list each way of writing a letter that is more than
        // one character (`ch`, `Ch`, `cH` and `CH`).
        let found = if compiled.starts.binary_search(&characters[at]).is_ok() {
            compiled
                .contractions
                .iter()
                .filter(|(letters, ..)| characters[at..].starts_with(letters))
                .max_by_key(|(letters, ..)| letters.len())
        } else {
            None
        };
        if let Some((letters, primary, secondary, tertiary)) = found {
            out.push(Weight {
                primary: *primary,
                minor: 0,
                secondary: *secondary,
                tertiary: *tertiary,
            });
            at += letters.len();
        } else {
            let (c, used) = if compose {
                composed(characters, at)
            } else {
                (characters[at], 1)
            };
            push_character(order, compiled, c, out);
            at += used;
        }
    }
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
    let compiled = order.compiled.get_or_init(|| compile(order));
    SCRATCH.with(|scratch| {
        let mut scratch = scratch.borrow_mut();
        let Scratch {
            characters,
            first,
            second,
        } = &mut *scratch;
        weights_into(a, order, compiled, characters, first);
        weights_into(b, order, compiled, characters, second);
        compare_weights(first, second, order.backward, sensitive)
    })
}

/// How two texts order by their weights: the first levels, then the second, then the third when `sensitive`.
fn compare_weights(
    first: &[Weight],
    second: &[Weight],
    backward: bool,
    sensitive: bool,
) -> Ordering {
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
    let secondary = if backward {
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
