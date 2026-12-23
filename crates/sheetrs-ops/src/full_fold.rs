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

/// A part of a pattern, as the folding reads it.
enum Part {
    /// A letter that is found as itself.
    Letter(char),
    /// A quantifier, which repeats what is before it.
    Quantifier,
    /// Anything else: a class, the opening of a group, an anchor.
    Other,
}

/// `pattern`, a program of the engine that ignores case, with the literals that have a full fold
/// written as the alternatives that find it. A pattern with a construct that is not read here (a
/// change of flags, a lookbehind, a reference to a named group, a comment) is left as written.
pub(crate) fn fold_literals(pattern: &str) -> String {
    rewrite(pattern).unwrap_or_else(|| pattern.to_owned())
}

fn rewrite(pattern: &str) -> Option<String> {
    let mut out = String::with_capacity(pattern.len());
    let mut copied = 0;
    // The letters that are next to each other, and where each is written.
    let mut run: Vec<(char, Range<usize>)> = Vec::new();
    let mut flush = |run: &mut Vec<(char, Range<usize>)>| {
        if let (Some(first), Some(last)) = (run.first(), run.last())
            && let Some(expansion) = expand(run)
        {
            out.push_str(&pattern[copied..first.1.start]);
            out.push_str(&expansion);
            copied = last.1.end;
        }
        run.clear();
    };
    let mut at = 0;
    while at < pattern.len() {
        let (part, end) = read(pattern, at)?;
        match part {
            Part::Letter(letter) => run.push((letter, at..end)),
            Part::Quantifier => {
                // The quantifier takes the last letter, which is then a run of its own.
                let taken = run.pop();
                flush(&mut run);
                if let Some(taken) = taken {
                    run.push(taken);
                    flush(&mut run);
                }
            }
            Part::Other => flush(&mut run),
        }
        at = end;
    }
    flush(&mut run);
    out.push_str(&pattern[copied..]);
    Some(out)
}

/// The part of `pattern` that starts at `at` and where it ends; `None` for one that is not read.
fn read(pattern: &str, at: usize) -> Option<(Part, usize)> {
    let c = pattern[at..].chars().next()?;
    let next = at + c.len_utf8();
    Some(match c {
        '\\' => return escape(pattern, next),
        '[' => (Part::Other, class_end(pattern, next)?),
        '(' => (Part::Other, group_start_end(pattern, next)?),
        '*' | '+' | '?' => (Part::Quantifier, next),
        '{' => {
            // A `{` that does not hold a count is a letter of the engine, which is not read.
            let count = &pattern[next..next + pattern[next..].find('}')?];
            let counts = count
                .bytes()
                .all(|byte| byte.is_ascii_digit() || byte == b',');
            (Part::Quantifier, counts.then_some(next + count.len() + 1)?)
        }
        '.' | '^' | '$' | '|' | ')' => (Part::Other, next),
        letter => (Part::Letter(letter), next),
    })
}

/// The part that the escape whose `\` is before `at` is.
fn escape(pattern: &str, at: usize) -> Option<(Part, usize)> {
    let c = pattern[at..].chars().next()?;
    let next = at + c.len_utf8();
    let braced = |from: usize| {
        let inner = pattern[from..].strip_prefix('{')?;
        let close = inner.find('}')?;
        Some((&inner[..close], from + close + 2))
    };
    let letter = |hex: &str, end: usize| {
        if !hex.bytes().all(|byte| byte.is_ascii_hexdigit()) {
            return None;
        }
        let code = u32::from_str_radix(hex, 16).ok()?;
        Some((Part::Letter(char::from_u32(code)?), end))
    };
    match c {
        'x' | 'u' => {
            if let Some((hex, end)) = braced(next) {
                return letter(hex, end);
            }
            let end = next + if c == 'x' { 2 } else { 4 };
            letter(pattern.get(next..end)?, end)
        }
        'p' | 'P' => {
            let end = match braced(next) {
                Some((_, end)) => end,
                None => next + pattern[next..].chars().next()?.len_utf8(),
            };
            Some((Part::Other, end))
        }
        'd' | 'D' | 'w' | 'W' | 's' | 'S' | 'h' | 'H' | 'R' | 'X' | 'b' | 'B' | 'A' | 'z' | 'Z'
        | 'a' | 'e' | 'f' | 'n' | 't' | 'r' | 'v' | '<' | '>' => Some((Part::Other, next)),
        'N' => Some((Part::Other, braced(next)?.1)),
        // A reference to a group, with all the digits of its number.
        '1'..='9' => {
            let digits = pattern[next..]
                .bytes()
                .take_while(u8::is_ascii_digit)
                .count();
            Some((Part::Other, next + digits))
        }
        c if c.is_ascii_alphanumeric() => None,
        c => Some((Part::Letter(c), next)),
    }
}

/// Where the class that starts before `at` ends, the classes inside it included.
fn class_end(pattern: &str, at: usize) -> Option<usize> {
    // A `]` first in a class, after its `^`, is one of its letters.
    let past_first = |from: usize| {
        let from = from + usize::from(pattern[from..].starts_with('^'));
        from + usize::from(pattern[from..].starts_with(']'))
    };
    let mut depth = 1_usize;
    let mut at = past_first(at);
    while let Some(c) = pattern[at..].chars().next() {
        at += c.len_utf8();
        match c {
            '\\' => at += pattern[at..].chars().next()?.len_utf8(),
            '[' => {
                depth += 1;
                at = past_first(at);
            }
            ']' => {
                depth -= 1;
                if depth == 0 {
                    return Some(at);
                }
            }
            _ => {}
        }
    }
    None
}

/// Where the opening of the group whose `(` is before `at` ends, its name included.
fn group_start_end(pattern: &str, at: usize) -> Option<usize> {
    let Some(rest) = pattern[at..].strip_prefix('?') else {
        return Some(at);
    };
    let kind = [":", "=", "!", ">"]
        .into_iter()
        .find(|kind| rest.starts_with(kind));
    if let Some(kind) = kind {
        return Some(at + 1 + kind.len());
    }
    // A named group. A lookbehind does not take alternatives of different lengths.
    let behind = rest.starts_with("<=") || rest.starts_with("<!");
    (!behind && (rest.starts_with('<') || rest.starts_with("P<")))
        .then(|| rest.find('>'))
        .flatten()
        .map(|found| at + 1 + found + 1)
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
                // A letter whose lower case is not one letter is left as it is written.
                None => match (letter.to_lowercase().count(), letter.to_lowercase().next()) {
                    (1, Some(lower)) => folded.push(lower),
                    _ => folded.push(letter),
                },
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
    // Checked on the way down, so that a long run does not nest without end.
    if out.len() > EXPANSION_LIMIT {
        return false;
    }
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

    #[test]
    fn a_pattern_keeps_what_it_finds_when_it_has_no_literal_to_fold_or_is_not_read() {
        for (pattern, text) in [
            (r"\<strasse\>", "strasse"),
            (r"(?-i)Strasse", "Strasse"),
            (r"(?-i:MASS)", "MASS"),
            (r"\pLss", "ass"),
            (r"(?P<first>a)(?P=first)", "aa"),
            (r"(?>a[)]ss)", "a)ss"),
            ("İst", "İstanbul"),
        ] {
            assert!(finds(pattern, text), "{pattern} {text}");
        }
        assert!(finds(r"(?>strasse)", "straße"));
        assert_eq!(fold_literals(&"s".repeat(30_000)), "s".repeat(30_000));
    }

    #[test]
    fn a_pattern_that_compiles_as_written_compiles_folded_and_finds_as_much() {
        for (pattern, text) in [
            (r"(?<=first )name", "first name"),
            (r"(?<!straße)x", "x"),
            (r"(a)(b)(c)(d)(e)(f)(g)(h)(i)(j)\10ss", "abcdefghijjss"),
            (r"[a[]]ss]x", "sx"),
            (r"[[^]]ss]x", "ax"),
            (r"a{[}ss]", "a{s"),
            (r"straße\h", "STRASSE1"),
            (r"[^^]ss", "aß"),
        ] {
            assert!(finds(pattern, text), "{pattern} {text}");
        }
        assert_eq!(fold_literals(r"ss\x+1"), r"ss\x+1");
    }

    #[test]
    fn what_commits_to_a_fold_or_denies_it_finds_nothing_as_in_the_oracle() {
        // The written pattern finds these texts and the oracle does not.
        for (pattern, text) in [
            (r"(?:ss)*+ß", "ß"),
            (r"(?>ss|)ß", "ß"),
            (r"(?>strass|stra)ß", "straß"),
            (r"(?:ß)?+ss", "ss"),
            (r"(?!strasse)straße", "straße"),
            (r"^(?!.*ss).+$", "maß"),
        ] {
            assert!(!finds(pattern, text), "{pattern} {text}");
        }
    }
}
