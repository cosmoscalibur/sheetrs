//! How a pattern of a criterion or a lookup is matched against a text, under the settings of the
//! document: wildcards, a regular expression or the text as it is, over the whole text or a part of
//! it. Letters never mind their case here; the case option of a document is for the operators of
//! comparison only.

use regex::{Regex, RegexBuilder};
use sheetrs_core::{SearchMode, Settings};

/// A text pattern ready to be matched against many texts.
#[derive(Debug, Clone)]
pub(crate) struct Matcher {
    kind: Kind,
}

#[derive(Debug, Clone)]
enum Kind {
    Wildcards {
        pattern: Vec<char>,
        whole: bool,
    },
    /// Wildcards whose pattern is in ASCII and lower case, which an ASCII text is matched with
    /// without allocating.
    AsciiWildcards {
        pattern: Vec<u8>,
        whole: bool,
    },
    /// The program and whether it has to match the whole text: a match of nothing is no match.
    Regex(Option<Regex>, bool),
    Literal {
        text: String,
        whole: bool,
    },
}

/// The largest compiled program of a pattern: a pattern past it matches nothing.
const REGEX_LIMIT: usize = 1 << 22;

fn lower(text: &str) -> String {
    text.to_lowercase()
}

impl Matcher {
    /// The matcher of `pattern`; `whole` is whether it has to match the whole text.
    pub(crate) fn new(settings: &Settings, pattern: &str, whole: bool) -> Self {
        let kind = match settings.search {
            SearchMode::Wildcards if pattern.is_ascii() => Kind::AsciiWildcards {
                pattern: pattern.to_ascii_lowercase().into_bytes(),
                whole,
            },
            SearchMode::Wildcards => Kind::Wildcards {
                pattern: lower(pattern).chars().collect(),
                whole,
            },
            SearchMode::Regex => {
                let anchored = if whole {
                    format!("^(?:{pattern})$")
                } else {
                    pattern.to_owned()
                };
                Kind::Regex(
                    RegexBuilder::new(&anchored)
                        .case_insensitive(true)
                        .size_limit(REGEX_LIMIT)
                        .build()
                        .ok(),
                    whole,
                )
            }
            SearchMode::Literal => Kind::Literal {
                text: lower(pattern),
                whole,
            },
        };
        Self { kind }
    }

    /// The matcher of a criterion or a lookup, which follows the whole-cell setting.
    pub(crate) fn for_cells(settings: &Settings, pattern: &str) -> Self {
        Self::new(settings, pattern, settings.whole_cell)
    }

    /// Whether `text` matches.
    pub(crate) fn is_match(&self, text: &str) -> bool {
        match &self.kind {
            Kind::Wildcards { pattern, whole } => {
                let text: Vec<char> = lower(text).chars().collect();
                wildcard(pattern, &text, *whole)
            }
            Kind::AsciiWildcards { pattern, whole } if text.is_ascii() => {
                wildcard_ascii(pattern, text.as_bytes(), *whole)
            }
            Kind::AsciiWildcards { pattern, whole } => {
                let pattern: Vec<char> = pattern.iter().map(|byte| char::from(*byte)).collect();
                let text: Vec<char> = lower(text).chars().collect();
                wildcard(&pattern, &text, *whole)
            }
            Kind::Regex(regex, true) => regex.as_ref().is_some_and(|regex| regex.is_match(text)),
            Kind::Regex(regex, false) => regex
                .as_ref()
                .is_some_and(|regex| regex.find_iter(text).any(|found| !found.is_empty())),
            Kind::Literal {
                text: wanted,
                whole,
            } => {
                let text = lower(text);
                if *whole {
                    text == *wanted
                } else {
                    text.contains(wanted.as_str())
                }
            }
        }
    }

    /// The character position of the first match in `text` from the character `from`, for the
    /// patterns that a search reads as a regular expression or as plain text; `None` for
    /// wildcards, which a search matches by its own tokens, and when nothing matches. A match
    /// that is empty is not one.
    pub(crate) fn find_from(&self, text: &str, from: usize) -> Option<usize> {
        let offset = text
            .char_indices()
            .nth(from)
            .map_or(text.len(), |(at, _)| at);
        let found = match &self.kind {
            Kind::Regex(regex, _) => regex
                .as_ref()?
                .find_at(text, offset)
                .filter(|found| !found.is_empty())
                .map(|found| found.start()),
            Kind::Literal { text: wanted, .. } => {
                let folded: Vec<char> = text.chars().map(fold).collect();
                let wanted: Vec<char> = wanted.chars().collect();
                (from..folded.len())
                    .find(|at| folded[*at..].starts_with(&wanted))
                    .map(|at| {
                        text.char_indices()
                            .nth(at)
                            .map_or(text.len(), |(byte, _)| byte)
                    })
            }
            Kind::Wildcards { .. } | Kind::AsciiWildcards { .. } => None,
        }?;
        Some(text[..found].chars().count())
    }
}

fn fold(c: char) -> char {
    let mut lowered = c.to_lowercase();
    match (lowered.next(), lowered.next()) {
        (Some(single), None) => single,
        _ => c,
    }
}

/// Whether the wildcard `pattern` matches `text`, all of it or a part of it: `*` stands for any
/// characters, `?` for one and `~` takes the next character as it is.
fn wildcard(pattern: &[char], text: &[char], whole: bool) -> bool {
    fn go(pattern: &[char], text: &[char], whole: bool) -> bool {
        match pattern.split_first() {
            None => !whole || text.is_empty(),
            Some(('*', rest)) => (0..=text.len()).any(|skip| go(rest, &text[skip..], whole)),
            Some(('?', rest)) => !text.is_empty() && go(rest, &text[1..], whole),
            Some(('~', rest)) if !rest.is_empty() => {
                text.first() == rest.first() && go(&rest[1..], &text[1..], whole)
            }
            Some((letter, rest)) => text.first() == Some(letter) && go(rest, &text[1..], whole),
        }
    }
    if whole {
        go(pattern, text, true)
    } else {
        (0..=text.len()).any(|start| go(pattern, &text[start..], false))
    }
}

/// [`wildcard`] for a pattern in lower case and a text, both in ASCII.
fn wildcard_ascii(pattern: &[u8], text: &[u8], whole: bool) -> bool {
    fn go(pattern: &[u8], text: &[u8], whole: bool) -> bool {
        match pattern.split_first() {
            None => !whole || text.is_empty(),
            Some((b'*', rest)) => (0..=text.len()).any(|skip| go(rest, &text[skip..], whole)),
            Some((b'?', rest)) => !text.is_empty() && go(rest, &text[1..], whole),
            Some((b'~', rest)) if !rest.is_empty() => {
                text.first()
                    .is_some_and(|byte| byte.eq_ignore_ascii_case(&rest[0]))
                    && go(&rest[1..], &text[1..], whole)
            }
            Some((letter, rest)) => {
                text.first()
                    .is_some_and(|byte| byte.eq_ignore_ascii_case(letter))
                    && go(rest, &text[1..], whole)
            }
        }
    }
    if whole {
        go(pattern, text, true)
    } else {
        (0..=text.len()).any(|start| go(pattern, &text[start..], false))
    }
}
