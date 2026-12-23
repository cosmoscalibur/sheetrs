//! The text of a [`Search`] made ready to match the text of many cells.
//!
//! Every syntax is matched by a regular expression. A text or a wildcard pattern that ignores case
//! is matched over the search fold of the text and of the pattern ([`push_folded`]), as the oracle
//! matches it: `ss` finds `Straße`. A regular expression is matched over the text as it is, with
//! the case of letters ignored one letter at a time.

use fancy_regex::{Captures, Regex, RegexBuilder};

use crate::{Matching, Search, Syntax};

/// The largest compiled program of a pattern, which bounds the memory that one search holds: a
/// pattern past it matches nothing, as one that does not compile.
const REGEX_LIMIT: usize = 1 << 22;

/// A search ready to match and replace.
pub(crate) struct Matcher {
    program: Regex,
    /// Whether the text is folded before it is matched.
    folded: bool,
    whole: bool,
    /// Whether the replacement reads `&`, `$n` and the escapes of a regular expression.
    expands: bool,
}

/// The letters of `c` in the search fold, appended to `out`.
fn push_folded(c: char, out: &mut String) {
    let mut letters = Vec::with_capacity(3);
    sheetrs_formula::search_fold(c, &mut letters);
    out.extend(letters);
}

/// The text in the search fold and, for each of its bytes, the bytes of `text` that it comes from.
fn fold_text(text: &str) -> (String, Vec<(usize, usize)>) {
    let mut folded = String::with_capacity(text.len());
    let mut origin = Vec::with_capacity(text.len());
    for (start, c) in text.char_indices() {
        let before = folded.len();
        push_folded(c, &mut folded);
        origin.resize(
            origin.len() + folded.len() - before,
            (start, start + c.len_utf8()),
        );
    }
    (folded, origin)
}

/// The program of a pattern that is a text or wildcards: `*` stands for any characters, line
/// breaks included, `?` for one and `\` takes the next character as it is, which is the escape
/// character of the oracle.
fn compile_literal(pattern: &str, wildcards: bool, fold: bool) -> String {
    let mut program = String::with_capacity(pattern.len() * 2);
    let push = |c: char, program: &mut String| {
        let mut letters = String::new();
        if fold {
            push_folded(c, &mut letters);
        } else {
            letters.push(c);
        }
        program.push_str(&fancy_regex::escape(&letters));
    };
    let mut chars = pattern.chars();
    while let Some(c) = chars.next() {
        match c {
            '?' if wildcards => program.push('.'),
            '*' if wildcards => program.push_str(".*"),
            '\\' if wildcards => push(chars.next().unwrap_or('\\'), &mut program),
            other => push(other, &mut program),
        }
    }
    program
}

impl Matcher {
    /// The matcher of `search`, or `None` when it matches no text: the text is empty, or it is a
    /// regular expression that does not compile (the oracle finds nothing for one it cannot read).
    pub(crate) fn new(search: &Search) -> Option<Self> {
        if search.text.is_empty() {
            return None;
        }
        let folded = !search.case_sensitive && search.syntax != Syntax::Regex;
        let source = match search.syntax {
            Syntax::Text => compile_literal(&search.text, false, folded),
            Syntax::Wildcards => compile_literal(&search.text, true, folded),
            Syntax::Regex => sheetrs_formula::engine_pattern(&search.text).into_owned(),
        };
        let build = |source: &str| {
            RegexBuilder::new(source)
                .case_insensitive(!search.case_sensitive && search.syntax == Syntax::Regex)
                .dot_matches_new_line(search.syntax == Syntax::Wildcards)
                .delegate_size_limit(REGEX_LIMIT)
                .build()
                .ok()
        };
        // The full fold of the literals only adds to what is found, so an expression that the
        // engine does not take with it is searched as written.
        let program = (search.syntax == Syntax::Regex && !search.case_sensitive)
            .then(|| crate::full_fold::fold_literals(&source))
            .and_then(|folded| build(&folded))
            .or_else(|| build(&source))?;
        Some(Self {
            program,
            folded,
            whole: search.matching == Matching::Whole,
            expands: search.syntax == Syntax::Regex,
        })
    }

    /// Whether the search finds `text`: its first match spans the whole text when the whole cell
    /// has to match, and otherwise some match of one character or more is in it.
    pub(crate) fn is_match(&self, text: &str) -> bool {
        self.replace(text, "").is_some()
    }

    /// The text with the matches replaced by `replacement`, or `None` when the search does not
    /// find it. A whole-cell match replaces all of the text; otherwise every match of one
    /// character or more is replaced and the empty ones are not matches. Matches of the folded
    /// text that fall in the letters of one character replace that character once (`s` makes
    /// `Straße` `xtraxe` when it is replaced by `x`).
    pub(crate) fn replace(&self, text: &str, replacement: &str) -> Option<String> {
        let (subject, origin) = if self.folded {
            let (folded, origin) = fold_text(text);
            (std::borrow::Cow::Owned(folded), Some(origin))
        } else {
            (std::borrow::Cow::Borrowed(text), None)
        };
        // The bytes of `text` that a match of the subject covers.
        let span = |start: usize, end: usize| match &origin {
            Some(origin) => (origin[start].0, origin[end - 1].1),
            None => (start, end),
        };
        let mut out = String::new();
        let mut last = 0;
        let mut found = false;
        for captures in self.program.captures_iter(subject.as_ref()) {
            // A text whose matches take too long to find is not found, so that no part of it
            // is replaced.
            let captures = captures.ok()?;
            let whole = captures.get(0)?;
            if whole.start() == whole.end() {
                continue;
            }
            if self.whole && (whole.start() != 0 || whole.end() != subject.len()) {
                return None;
            }
            let (start, end) = span(whole.start(), whole.end());
            if start < last {
                continue;
            }
            out.push_str(&text[last..start]);
            self.push_replacement(&captures, replacement, &mut out);
            last = end;
            found = true;
            if self.whole {
                break;
            }
        }
        if !found {
            return None;
        }
        out.push_str(&text[last..]);
        Some(out)
    }

    /// Appends `replacement` for one match. A regular expression reads `&` and `$0` as the
    /// match and `$1` to `$9` as its groups (a group that is not there is empty), after `\\` is
    /// read as `\`; then `\&` and `\$` are those characters and `\t` a tab, and any other
    /// backslash stays. The other syntaxes write the replacement as it is.
    fn push_replacement(&self, captures: &Captures<'_, str>, replacement: &str, out: &mut String) {
        if !self.expands {
            out.push_str(replacement);
            return;
        }
        let replacement = replacement.replace("\\\\", "\\");
        let mut chars = replacement.chars().peekable();
        while let Some(c) = chars.next() {
            match c {
                '\\' => match chars.peek() {
                    Some('&' | '$') => out.extend(chars.next()),
                    Some('t') => {
                        chars.next();
                        out.push('\t');
                    }
                    _ => out.push('\\'),
                },
                '&' => out.push_str(captures.get(0).map_or("", |m| m.as_str())),
                '$' => match chars.peek().and_then(|d| d.to_digit(10)) {
                    Some(group) => {
                        chars.next();
                        let group = usize::try_from(group)
                            .ok()
                            .and_then(|index| captures.get(index));
                        out.push_str(group.map_or("", |m| m.as_str()));
                    }
                    None => out.push('$'),
                },
                other => out.push(other),
            }
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::SearchIn;

    #[test]
    fn an_expression_whose_fold_does_not_compile_is_searched_as_written() {
        // As deep as the engine takes, so the groups of the fold go past it.
        let text = format!("{}ss{}", "(".repeat(62), ")".repeat(62));
        let search = Search {
            text: text.clone(),
            matching: Matching::Contains,
            case_sensitive: false,
            by_row: false,
            syntax: Syntax::Regex,
            look_in: SearchIn::Values,
            filtered_rows: false,
        };
        let folded = crate::full_fold::fold_literals(&text);
        assert!(RegexBuilder::new(&folded).build().is_err(), "{folded}");
        let matcher = Matcher::new(&search).expect("the written pattern");
        assert!(matcher.is_match("SS"));
    }
}
