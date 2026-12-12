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
    ASCII, COMBINING, COMMON, COMPOSITIONS, CONTRACTION_BASE, COPY, EXPANSION_PARTS, EXPANSIONS,
    Expansion, IDEOGRAPH_NUMBERS_LENGTHS, IDEOGRAPH_NUMBERS_STARTS, IDEOGRAPH_ORDERS,
    IDEOGRAPH_RANGES, IDEOGRAPHS, IdeographOrder, Marks, Order, RELATION_SHIFT, ROOT_ITEMS,
    ROOT_RELATIONS, SPACING, SPACING_S,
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
    /// The characters that are a letter and a mark where the other case of the letter has no character with that
    /// mark (`İ` is `I` and a dot above, and `i` and a dot above are the same letter without regard to case), by
    /// character, with whether the letter of the character is a capital.
    twinless: Vec<(char, bool)>,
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
    let twinless = twinless_in(&characters);
    Compiled {
        characters,
        contractions,
        starts,
        twinless,
        ascii,
        ideographs,
        ranks: OnceLock::new(),
    }
}

/// The first level of a character that the entries list.
fn primary_of(characters: &[Entry], c: char) -> Option<u32> {
    characters
        .binary_search_by_key(&c, |entry| entry.0)
        .ok()
        .map(|at| characters[at].1)
}

/// The letter of the other case of `c`, when it is one character.
fn other_case(c: char) -> Option<char> {
    let letters: Vec<char> = if c.is_lowercase() {
        c.to_uppercase().collect()
    } else if c.is_uppercase() {
        c.to_lowercase().collect()
    } else {
        return None;
    };
    match letters[..] {
        [letter] => Some(letter),
        _ => None,
    }
}

/// The characters of the entries that are a letter and a mark whose other case has no character with that mark
/// (`İ`, `ǰ`) and that share the first level of the letter, with whether the letter is a capital.
fn twinless_in(characters: &[Entry]) -> Vec<(char, bool)> {
    let mut found: Vec<(char, bool)> = COMPOSITIONS
        .iter()
        .filter_map(|&(base, mark, joined)| {
            let (base, mark, joined) = (
                char::from_u32(u32::from(base))?,
                char::from_u32(u32::from(mark))?,
                char::from_u32(u32::from(joined))?,
            );
            let twin_joins = other_case(base).is_some_and(|twin| join(twin, mark).is_some());
            let own = primary_of(characters, joined)?;
            (!twin_joins && primary_of(characters, base) == Some(own))
                .then_some((joined, base.is_uppercase()))
        })
        .collect();
    found.sort_unstable();
    found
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
        push_run(order, compiled, &parts, &[], out);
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

/// The character that a letter and a mark make, if they make one.
fn join(c: char, mark: char) -> Option<char> {
    let key = (u32::from(c), u32::from(mark));
    COMPOSITIONS
        .binary_search_by(|(first, next, _)| (u32::from(*first), u32::from(*next)).cmp(&key))
        .ok()
        .and_then(|found| char::from_u32(u32::from(COMPOSITIONS[found].2)))
}

/// The combining class of a character: 0 for a character that is not a mark.
fn combining_class(c: char) -> u8 {
    if c.is_ascii() {
        return 0;
    }
    let code = u32::from(c);
    COMBINING
        .binary_search_by(|&(first, last, _)| {
            if u32::from(last) < code {
                Ordering::Less
            } else if u32::from(first) > code {
                Ordering::Greater
            } else {
                Ordering::Equal
            }
        })
        .map_or(0, |found| COMBINING[found].2)
}

/// The letter and the mark that a character is made of, if it is one.
fn split(c: char) -> Option<(char, char)> {
    static BY_JOINED: OnceLock<Vec<(u16, u16, u16)>> = OnceLock::new();
    let by_joined = BY_JOINED.get_or_init(|| {
        let mut sorted = COMPOSITIONS.to_vec();
        sorted.sort_unstable_by_key(|&(_, _, joined)| joined);
        sorted
    });
    let code = u16::try_from(u32::from(c)).ok()?;
    let at = by_joined
        .binary_search_by_key(&code, |&(_, _, joined)| joined)
        .ok()?;
    let (letter, mark, _) = by_joined[at];
    Some((char::from_u32(letter.into())?, char::from_u32(mark.into())?))
}

/// Appends the character and the marks it is made of, down to a letter that is none.
fn push_split(c: char, out: &mut Vec<char>) {
    match split(c) {
        Some((letter, mark)) => {
            push_split(letter, out);
            out.push(mark);
        }
        None => out.push(c),
    }
}

/// Joins to the character at `start` the marks that follow it and that `accept` takes, given the character, the
/// mark and the greatest class of the marks that stay between them; a mark that a mark of its class or a higher one
/// is between it and the character does not join. The marks that stay keep their order.
fn join_marks(out: &mut Vec<char>, start: usize, accept: &dyn Fn(char, char, u8) -> bool) {
    let mut base = out[start];
    let mut kept = start + 1;
    let mut blocking = 0;
    for read in start + 1..out.len() {
        let mark = out[read];
        let class = combining_class(mark);
        let joined = join(base, mark)
            .filter(|_| blocking < class)
            .filter(|_| accept(base, mark, blocking));
        if let Some(joined) = joined {
            base = joined;
        } else {
            out[kept] = mark;
            kept += 1;
            blocking = blocking.max(class);
        }
    }
    out[start] = base;
    out.truncate(kept);
}

/// Writes the text with the marks that follow a character joined to it as the order reads them into `out`. An
/// order that `reads_decomposed` takes the characters as their letters and marks in the order of the classes of the
/// marks; any other leaves the marks as written, and a mark that makes a letter of its own with the character
/// (`joins_letter`) is joined to it past the marks of a lower class between them.
fn normalize_into(
    characters: &[char],
    reads_decomposed: bool,
    joins_letter: &dyn Fn(char, char) -> bool,
    out: &mut Vec<char>,
) {
    out.clear();
    let mut at = 0;
    while at < characters.len() {
        let mut end = at + 1;
        while end < characters.len() && combining_class(characters[end]) != 0 {
            end += 1;
        }
        let start = out.len();
        if reads_decomposed {
            characters[at..end].iter().for_each(|&c| push_split(c, out));
            out[start + 1..].sort_by_key(|&mark| combining_class(mark));
        } else {
            // A character with marks after it is its letter and its mark, which a later mark may make a letter of
            // its own with.
            if end == at + 1 {
                out.push(characters[at]);
            } else {
                push_split(characters[at], out);
                out.extend_from_slice(&characters[at + 1..end]);
            }
        }
        if reads_decomposed {
            join_marks(out, start, &|_, _, _| true);
        } else {
            // The letters of their own first, so that a mark between does not take the joint of the letter.
            join_marks(out, start, &|base, mark, _| joins_letter(base, mark));
            join_marks(out, start, &|_, _, blocking| blocking == 0);
        }
        at = end;
    }
}

/// A character joined with the marks that follow it that make one character with it, how many characters that took,
/// and whether the letter is the other case of the one that the character is written with (`i` and a dot above is
/// `İ`, a character of `twinless`).
fn composed_at(characters: &[char], at: usize, twinless: &[(char, bool)]) -> (char, usize, bool) {
    let (mut c, mut used, mut other) = (characters[at], 1, false);
    // The marks are not ASCII.
    while let Some(mark) = characters.get(at + used).filter(|mark| !mark.is_ascii()) {
        let Some((joined, flipped)) = join(c, *mark).map(|joined| (joined, false)).or_else(|| {
            let joined = join(other_case(c)?, *mark)?;
            twinless
                .binary_search_by_key(&joined, |(listed, _)| *listed)
                .ok()
                .map(|_| (joined, true))
        }) else {
            break;
        };
        c = joined;
        used += 1;
        other ^= flipped;
    }
    (c, used, other)
}

/// The characters and the weights of the texts that are being compared, kept for the next comparison so that none
/// allocates.
#[derive(Default)]
struct Scratch {
    characters: Vec<char>,
    composed: Vec<char>,
    twins: Vec<bool>,
    first: Vec<Weight>,
    second: Vec<Weight>,
}

thread_local! {
    static SCRATCH: std::cell::RefCell<Scratch> = std::cell::RefCell::default();
}

/// Writes the weights of a text into `out`: the letters that are written with the marks that make them one character
/// are that character, and a run of letters that the order sorts as one letter is one weight. `characters` and
/// `composed` are the buffers of the text, before and after the marks are joined, and `twins` tells which characters
/// of `composed` are written with the other case of their letter.
fn weights_into(
    text: &str,
    order: &Order,
    compiled: &Compiled,
    buffers: (&mut Vec<char>, &mut Vec<char>, &mut Vec<bool>),
    out: &mut Vec<Weight>,
) {
    let (characters, composed, twins) = buffers;
    characters.clear();
    // `composed` holds the text as written until the marks are joined.
    composed.clear();
    composed.extend(text.chars());
    let joins_letter = |letter: char, mark: char| {
        join(letter, mark).is_some_and(|joined| {
            primary_of(&compiled.characters, joined) != primary_of(&compiled.characters, letter)
        })
    };
    normalize_into(
        composed,
        order.marks == Marks::Decomposed,
        &joins_letter,
        characters,
    );
    composed.clear();
    let mut at = 0;
    twins.clear();
    while at < characters.len() {
        let (c, used, other) = composed_at(characters, at, &compiled.twinless);
        composed.push(c);
        twins.push(other);
        at += used;
    }
    out.clear();
    push_run(order, compiled, composed, twins, out);
    // A character that counts at no level (a space that the locale ignores) is not in the text.
    out.retain(|w| w.primary != 0 || w.secondary != 0);
}

/// Whether a capital letter adds to the third level of what it is written in: not where capitals sort first.
fn capital_counts(order: &Order, capital: bool) -> bool {
    capital != order.upper_first
}

/// Pushes the weights of the characters of a text, whose marks are already joined to their letters (the parts of an
/// expansion are the letter and the mark apart that the locale has not tailored). `twins` tells which characters
/// are written with the other case of their letter; a character of `twinless` counts as a capital when its letter
/// is.
fn push_run(
    order: &Order,
    compiled: &Compiled,
    characters: &[char],
    twins: &[bool],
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
            let c = characters[at];
            push_character(order, compiled, c, out);
            if let Ok(found) = compiled
                .twinless
                .binary_search_by_key(&c, |(listed, _)| *listed)
            {
                let capital = compiled.twinless[found].1 != twins.get(at).copied().unwrap_or(false);
                if let Some(last) = out.last_mut() {
                    last.tertiary += u8::from(capital_counts(order, capital));
                }
            }
            at += 1;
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
            composed,
            twins,
            first,
            second,
        } = &mut *scratch;
        weights_into(a, order, compiled, (characters, composed, twins), first);
        weights_into(b, order, compiled, (characters, composed, twins), second);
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

#[cfg(test)]
mod tests {
    use super::*;
    use crate::collation_data::ORDERS;

    /// The third level of a weight is the level of its character, plus that of the expansion that spells it, plus
    /// one for each change of case: the sum of the greatest of each stays in a byte for every order.
    #[test]
    fn third_level_of_every_order_fits_a_byte() {
        let expansion_most = |table: &[Expansion]| table.iter().map(|e| e.4).max().unwrap_or(0);
        for order in &ORDERS {
            let compiled = compile(order);
            let character_most = compiled
                .characters
                .iter()
                .map(|entry| entry.3)
                .chain(compiled.contractions.iter().map(|entry| entry.3))
                .max()
                .unwrap_or(0);
            let expansion = expansion_most(order.expansions).max(expansion_most(EXPANSIONS));
            let most = u32::from(character_most) + u32::from(expansion) + 2;
            assert!(u8::try_from(most).is_ok(), "{most}");
        }
    }
}
