//! How the office tells two names of sheets, of defined names or of criteria apart.

/// The letters that the comparison keeps as they are, whose upper case is another letter in the
/// office's reading: the Kelvin, Ohm and Angstrom signs, the capital theta symbol, two Coptic
/// letters and the dotted capital `İ`.
const KEPT: [char; 7] = [
    '\u{212A}', '\u{2126}', '\u{212B}', '\u{3F4}', '\u{2CEB}', '\u{2CEC}', '\u{130}',
];

/// The letters that the office compares for `letter`: its upper case, as Unicode gives it (a
/// letter can become several, as `ﬁ` becomes `FI`), with `ß` and `ẞ` as one letter and the
/// letters of the table of exceptions as themselves.
fn comparison_letters(letter: char) -> impl Iterator<Item = char> {
    let kept = match letter {
        'ß' | 'ẞ' => Some('ß'),
        other => KEPT.contains(&other).then_some(other),
    };
    let uppercased = kept.is_none().then(|| letter.to_uppercase());
    kept.into_iter().chain(uppercased.into_iter().flatten())
}

/// Adds to `out` the letters that the office compares for `letter`: its upper case, but for `ß`,
/// `ẞ` and the letters of the table of exceptions.
pub fn push_comparison_letters<E: Extend<char>>(letter: char, out: &mut E) {
    out.extend(comparison_letters(letter));
}

/// The text that two names share when the office takes them for the same name: the letters of
/// each character that [`push_comparison_letters`] gives.
#[must_use]
pub fn uppercase_name(name: &str) -> String {
    let mut uppercased = String::with_capacity(name.len());
    for character in name.chars() {
        // The texts of formulas go through here, and an ASCII letter needs none of the exceptions.
        if character.is_ascii() {
            uppercased.push(character.to_ascii_uppercase());
        } else {
            push_comparison_letters(character, &mut uppercased);
        }
    }
    uppercased
}

/// Whether the office takes `left` and `right` for the same name, which it does when
/// [`uppercase_name`] gives the same text for both.
#[must_use]
pub fn is_same_name(left: &str, right: &str) -> bool {
    // An ASCII letter is compared as one letter, so two that differ tell the names apart.
    if let (Some(first), Some(other)) = (left.bytes().next(), right.bytes().next())
        && first.is_ascii()
        && other.is_ascii()
        && !first.eq_ignore_ascii_case(&other)
    {
        return false;
    }
    if left.is_ascii() && right.is_ascii() {
        return left.eq_ignore_ascii_case(right);
    }
    left == right
        || left
            .chars()
            .flat_map(comparison_letters)
            .eq(right.chars().flat_map(comparison_letters))
}

#[cfg(test)]
mod tests {
    use super::{is_same_name, uppercase_name};

    #[test]
    fn names_are_the_same_when_their_upper_case_is() {
        let names = [
            "",
            "a",
            "A",
            "ab",
            "Ab",
            "a\u{df}",
            "\u{df}",
            "\u{1e9e}",
            "ss",
            "\u{fb01}",
            "FI",
            "fi",
            "s",
            "\u{17f}",
            "i",
            "\u{131}",
            "\u{130}",
            "k",
            "\u{212a}",
            "\u{e9}t\u{e9}",
            "\u{c9}T\u{c9}",
        ];
        for left in names {
            for right in names {
                assert_eq!(
                    is_same_name(left, right),
                    uppercase_name(left) == uppercase_name(right),
                    "{left:?} and {right:?}"
                );
            }
        }
    }

    #[test]
    fn sheet_names_compare_as_the_office_compares_them() {
        let table = std::fs::read_to_string(concat!(
            env!("CARGO_MANIFEST_DIR"),
            "/../sheetrs-testkit/data/sheet_name_observations.tsv"
        ))
        .expect("the table of observations");
        let mut checked = 0;
        for line in table.lines() {
            let fields: Vec<&str> = line.split('\t').collect();
            if let ["match", name, other, found] = fields[..] {
                assert_eq!(
                    is_same_name(name, other),
                    found == "yes",
                    "{name} and {other}"
                );
                checked += 1;
            }
        }
        assert!(checked > 0);
    }
}
