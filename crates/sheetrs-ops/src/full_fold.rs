//! The full case folding of the literals of a regular expression, as the oracle does it when it
//! ignores case: a literal `ss` also finds `ß`, and `ß` finds `SS`. Each run of literals is folded
//! as one string; a quantifier, a group or a class ends the run.

use std::ops::Range;

/// The letters that fold to more than one, with the letters they fold to.
const LIGATURES: [(&str, &str); 8] = [
    ("ss", "ß"),
    ("ff", "ﬀ"),
    ("fi", "ﬁ"),
    ("fl", "ﬂ"),
    ("ffi", "ﬃ"),
    ("ffl", "ﬄ"),
    ("st", "ﬅ"),
    ("st", "ﬆ"),
];

/// The longest a run grows to: one that overlaps itself many times (`ssssssssssssssss`) is left as
/// written.
const EXPANSION_LIMIT: usize = 1024;

/// The literal letters of the pattern that are next to each other, and where each is written.
#[derive(Default)]
struct Run(Vec<(char, Range<usize>)>);

/// `pattern`, a program of the engine that ignores case, with the literals that have a full fold
/// written as the alternatives that find it.
pub(crate) fn fold_literals(pattern: &str) -> String {
    // In these, what looks like a literal is not one.
    if pattern.contains("\\Q") || pattern.contains("(?x") {
        return pattern.to_owned();
    }
    let mut out = String::with_capacity(pattern.len());
    let mut copied = 0;
    let mut flush = |run: &mut Run| {
        let Some((start, end)) = run
            .0
            .first()
            .zip(run.0.last())
            .map(|(first, last)| (first.1.start, last.1.end))
        else {
            return;
        };
        if let Some(expansion) = expand(&run.0) {
            out.push_str(&pattern[copied..start]);
            out.push_str(&expansion);
            copied = end;
        }
        run.0.clear();
    };
    let mut run = Run::default();
    let mut at = 0;
    while let Some(c) = pattern[at..].chars().next() {
        let next = at + c.len_utf8();
        match c {
            '\\' => {
                let (literal, end) = escape(pattern, next);
                match literal {
                    Some(letter) => run.0.push((letter, at..end)),
                    None => flush(&mut run),
                }
                at = end;
                continue;
            }
            '[' => {
                flush(&mut run);
                at = class_end(pattern, next);
                continue;
            }
            '(' => {
                flush(&mut run);
                at = group_start_end(pattern, next);
                continue;
            }
            '*' | '+' | '?' | '{' => {
                // The quantifier takes the last letter, which is then a run of its own.
                let taken = run.0.pop();
                flush(&mut run);
                if let Some(taken) = taken {
                    run.0.push(taken);
                    flush(&mut run);
                }
                at = if c == '{' {
                    pattern[next..]
                        .find('}')
                        .map_or(pattern.len(), |found| next + found + 1)
                } else {
                    next
                };
                continue;
            }
            '.' | '^' | '$' | '|' | ')' => flush(&mut run),
            letter => run.0.push((letter, at..next)),
        }
        at = next;
    }
    flush(&mut run);
    out.push_str(&pattern[copied..]);
    out
}

/// The letter that the escape after the `\` at `at - 1` stands for, when it stands for one, and
/// where the escape ends.
fn escape(pattern: &str, at: usize) -> (Option<char>, usize) {
    let Some(c) = pattern[at..].chars().next() else {
        return (None, at);
    };
    let next = at + c.len_utf8();
    let braced = |from: usize| {
        let inner = pattern[from..].strip_prefix('{')?;
        let close = inner.find('}')?;
        Some((&inner[..close], from + close + 2))
    };
    let code = |hex: &str| u32::from_str_radix(hex, 16).ok().and_then(char::from_u32);
    match c {
        'x' | 'u' => {
            if let Some((hex, end)) = braced(next) {
                return (code(hex), end);
            }
            let digits = if c == 'x' { 2 } else { 4 };
            pattern
                .get(next..next + digits)
                .map_or((None, next), |hex| (code(hex), next + digits))
        }
        'p' | 'P' | 'k' | 'g' | 'N' => {
            let end = pattern[next..]
                .starts_with(['{', '<', '\''])
                .then(|| pattern[next + 1..].find(['}', '>', '\'']))
                .flatten()
                .map_or(next, |found| next + found + 2);
            (None, end)
        }
        c if c.is_alphanumeric() && c.is_ascii() => (None, next),
        c => (Some(c), next),
    }
}

/// Where the class that starts before `at` ends, the classes inside it included.
fn class_end(pattern: &str, at: usize) -> usize {
    let mut depth = 1_usize;
    let mut chars = pattern[at..].char_indices();
    // A `]` first in the class is one of its letters.
    let mut first = true;
    while let Some((offset, c)) = chars.next() {
        match c {
            '\\' => {
                chars.next();
            }
            '[' => depth += 1,
            ']' if !first => {
                depth -= 1;
                if depth == 0 {
                    return at + offset + 1;
                }
            }
            _ => {}
        }
        first = first && c == '^';
    }
    pattern.len()
}

/// Where the opening of the group whose `(` is before `at` ends: its name or flags included.
fn group_start_end(pattern: &str, at: usize) -> usize {
    let Some(rest) = pattern[at..].strip_prefix('?') else {
        return at;
    };
    let named = rest.starts_with("P<")
        || rest.starts_with('\'')
        || (rest.starts_with('<') && !rest.starts_with("<=") && !rest.starts_with("<!"));
    let end = if rest.starts_with('#') {
        rest.find(')')
    } else if named {
        rest.find(['>'])
            .or_else(|| rest[1..].find('\'').map(|found| found + 1))
    } else {
        rest.find([':', '=', '!', ')'])
    };
    end.map_or(pattern.len(), |found| at + 1 + found + 1)
}

/// The program that finds the full fold of the letters of `run`, or `None` when it finds no more
/// than what is written.
fn expand(run: &[(char, Range<usize>)]) -> Option<String> {
    let mut folded = String::with_capacity(run.len());
    for &(letter, _) in run {
        match letter {
            'ß' | 'ẞ' => folded.push_str("ss"),
            letter => match LIGATURES.iter().find(|(_, one)| one.starts_with(letter)) {
                Some((letters, _)) => folded.push_str(letters),
                None => folded.extend(letter.to_lowercase()),
            },
        }
    }
    if !LIGATURES
        .iter()
        .any(|(letters, _)| folded.contains(letters))
    {
        return None;
    }
    let mut out = String::new();
    write_from(&folded, &mut out).then(|| format!("(?:{out})"))
}

/// Writes in `out` the program that finds `folded`, with the letters that one ligature stands for
/// written both ways. `false` when it grows past [`EXPANSION_LIMIT`].
fn write_from(folded: &str, out: &mut String) -> bool {
    // Up to the first place where a ligature can stand, there is one way only.
    let plain = folded
        .char_indices()
        .map(|(at, _)| at)
        .find(|&at| {
            LIGATURES
                .iter()
                .any(|(letters, _)| folded[at..].starts_with(letters))
        })
        .unwrap_or(folded.len());
    out.push_str(&fancy_regex::escape(&folded[..plain]));
    let rest = &folded[plain..];
    let Some(first) = rest.chars().next() else {
        return out.len() <= EXPANSION_LIMIT;
    };
    out.push_str("(?:");
    out.push_str(&fancy_regex::escape(&rest[..first.len_utf8()]));
    if !write_from(&rest[first.len_utf8()..], out) {
        return false;
    }
    for (letters, ligature) in LIGATURES {
        if let Some(after) = rest.strip_prefix(letters) {
            out.push('|');
            out.push_str(ligature);
            if !write_from(after, out) {
                return false;
            }
        }
    }
    out.push(')');
    out.len() <= EXPANSION_LIMIT
}

#[cfg(test)]
mod tests {
    use super::*;

    /// Whether the folded `pattern` finds something in `text`, ignoring case.
    fn finds(pattern: &str, text: &str) -> bool {
        fancy_regex::RegexBuilder::new(&fold_literals(pattern))
            .case_insensitive(true)
            .build()
            .expect("a program")
            .is_match(text)
            .expect("a match")
    }

    #[test]
    fn literals_find_their_full_fold_as_the_oracle_does() {
        for (pattern, found, not_found) in [
            ("straße", "STRASSE", "strae"),
            ("strasse", "straße", "strase"),
            ("^ss$", "ẞ", "s"),
            ("s\\x73", "ß", "s"),
            ("\\ß", "ss", "s"),
            ("^ß+$", "ssß", "s"),
            ("a(ss|x)e", "aße", "ase"),
            ("sss", "ßs", "ß"),
            ("ffi", "fﬁ", "fi"),
            ("st", "ﬆ", "s"),
        ] {
            assert!(finds(pattern, found), "{pattern} {found}");
            assert!(!finds(pattern, not_found), "{pattern} {not_found}");
        }
    }

    #[test]
    fn a_quantifier_a_group_or_a_class_ends_a_literal_as_in_the_oracle() {
        // The oracle does not find `ß` with any of these.
        for pattern in ["^ss+$", "^s(s)$", "^(?:s)s$", "^s{2}$", "^s[s]$", "^.s$"] {
            assert!(!finds(pattern, "ß"), "{pattern}");
        }
        assert!(!finds("stra.e", "STRASSE"));
        assert!(!finds("stra[ß]e", "strasse"));
    }
}
