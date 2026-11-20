//! The text functions of the catalog that count in bytes: a character of the wide scripts takes two.

use sheetrs_core::ErrorKind;

use super::text::{fold, matches_at, wildcard};
use super::{Args, Operand, Run, count_arg, count_result, error, invalid, string, text, whole};

/// The number of arguments and the calculation of the function called `name`, when it is one of
/// these text functions.
pub(super) fn find(name: &str) -> Option<(usize, usize, Run)> {
    Some(match name {
        "LENB" => (1, 1, length),
        "LEFTB" => (1, 2, |a| edge(a, true)),
        "RIGHTB" => (1, 2, |a| edge(a, false)),
        "MIDB" => (3, 3, middle),
        "FINDB" => (2, 3, |a| position(a, false)),
        "SEARCHB" => (2, 3, |a| position(a, true)),
        "REPLACEB" => (4, 4, replace),
        _ => return None,
    })
}

/// The bytes of a character: the characters of the wide scripts, the half and full width forms
/// and those outside the basic plane take two.
fn width(c: char) -> usize {
    let wide = matches!(
        u32::from(c),
        0x1100..=0x11FF
            | 0x2E80..=0x2FDF
            | 0x2FF0..=0x31EF
            | 0x3200..=0x4DBF
            | 0x4E00..=0xA4CF
            | 0xAC00..=0xD7AF
            | 0xF900..=0xFAFF
            | 0xFE30..=0xFE4F
            | 0xFF00..=0xFFEF
            | 0x1_0000..
    );
    if wide { 2 } else { 1 }
}

fn total(chars: &[char]) -> usize {
    chars.iter().map(|c| width(*c)).sum()
}

/// The characters in the bytes from `from` up to `to`; a character that the range cuts is a space.
fn slice(chars: &[char], from: usize, to: usize) -> String {
    let mut out = String::new();
    let mut at = 0;
    for c in chars {
        let end = at + width(*c);
        if at >= from && end <= to {
            out.push(*c);
        } else {
            for _ in at.max(from)..end.min(to) {
                out.push(' ');
            }
        }
        at = end;
    }
    out
}

fn length(args: &mut Args<'_, '_>) -> Operand {
    match text(args, 0) {
        Ok(source) => count_result(source.chars().map(width).sum()),
        Err(kind) => error(kind),
    }
}

fn edge(args: &mut Args<'_, '_>, from_start: bool) -> Operand {
    let (source, count) = match (text(args, 0), count_arg(args, 1, 1.0)) {
        (Ok(source), Ok(count)) => (source, count),
        (Err(kind), _) | (_, Err(kind)) => return error(kind),
    };
    if count < 0.0 {
        return invalid();
    }
    let chars: Vec<char> = source.chars().collect();
    let size = total(&chars);
    let count = whole(count).min(size);
    string(if from_start {
        slice(&chars, 0, count)
    } else {
        slice(&chars, size - count, size)
    })
}

fn middle(args: &mut Args<'_, '_>) -> Operand {
    let (source, start, count) = match (text(args, 0), args.number(1), args.number(2)) {
        (Ok(source), Ok(start), Ok(count)) => (source, start, count),
        (Err(kind), ..) | (_, Err(kind), _) | (.., Err(kind)) => return error(kind),
    };
    if start < 1.0 || count < 0.0 {
        return invalid();
    }
    let chars: Vec<char> = source.chars().collect();
    let from = whole(start) - 1;
    string(slice(&chars, from, from.saturating_add(whole(count))))
}

/// The byte where each character starts.
fn starts(chars: &[char]) -> Vec<usize> {
    let mut at = 0;
    chars
        .iter()
        .map(|c| {
            let start = at;
            at += width(*c);
            start
        })
        .collect()
}

/// `FINDB` and `SEARCHB`: the byte of the first match from the byte `start`.
fn position(args: &mut Args<'_, '_>, searching: bool) -> Operand {
    let (pattern, source, start) = match (text(args, 0), text(args, 1), count_arg(args, 2, 1.0)) {
        (Ok(pattern), Ok(source), Ok(start)) => (pattern, source, start),
        (Err(kind), ..) | (_, Err(kind), _) | (.., Err(kind)) => return error(kind),
    };
    if start < 1.0 {
        return invalid();
    }
    let chars: Vec<char> = source.chars().collect();
    let from = whole(start) - 1;
    if !searching && from >= total(&chars) {
        return invalid();
    }
    if pattern.is_empty() {
        return error(ErrorKind::Value);
    }
    let found = if searching {
        let folded: Vec<char> = chars.iter().copied().map(fold).collect();
        let tokens = wildcard(&pattern.chars().map(fold).collect::<String>());
        starts(&chars)
            .into_iter()
            .enumerate()
            .find(|(at, byte)| *byte >= from && matches_at(&tokens, &folded[*at..]))
    } else {
        let wanted: Vec<char> = pattern.chars().collect();
        starts(&chars)
            .into_iter()
            .enumerate()
            .find(|(at, byte)| *byte >= from && chars[*at..].starts_with(&wanted))
    };
    found.map_or_else(
        || error(ErrorKind::Value),
        |(_, byte)| count_result(byte + 1),
    )
}

fn replace(args: &mut Args<'_, '_>) -> Operand {
    let numbers = (text(args, 0), args.number(1), args.number(2), text(args, 3));
    let (source, start, count, new) = match numbers {
        (Ok(source), Ok(start), Ok(count), Ok(new)) => (source, start, count, new),
        (Err(kind), ..) | (_, Err(kind), ..) | (_, _, Err(kind), _) | (.., Err(kind)) => {
            return error(kind);
        }
    };
    if start < 1.0 || count < 0.0 {
        return invalid();
    }
    let chars: Vec<char> = source.chars().collect();
    let size = total(&chars);
    let from = whole(start) - 1;
    let to = from.saturating_add(whole(count));
    if from >= size || to > size {
        return invalid();
    }
    string(format!(
        "{}{}{}",
        slice(&chars, 0, from),
        new,
        slice(&chars, to, size)
    ))
}
