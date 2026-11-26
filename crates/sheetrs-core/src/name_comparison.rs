//! How the office tells two names of sheets, of defined names or of criteria apart.

/// The letters that the comparison keeps as they are, whose upper case is another letter in the
/// office's reading: the Kelvin, Ohm and Angstrom signs, the capital theta symbol, two Coptic
/// letters and the dotted capital `İ`.
const KEPT: [char; 7] = [
    '\u{212A}', '\u{2126}', '\u{212B}', '\u{3F4}', '\u{2CEB}', '\u{2CEC}', '\u{130}',
];

/// Adds to `out` the letters of `letter` that the office compares: its upper case, as Unicode
/// gives it (a letter can become several, as `ﬁ` becomes `FI`), with `ß` and `ẞ` as one letter
/// and the letters of the table of exceptions as themselves.
pub fn push_comparison_letters<E: Extend<char>>(letter: char, out: &mut E) {
    match letter {
        'ß' | 'ẞ' => out.extend(['ß']),
        other if KEPT.contains(&other) => out.extend([other]),
        other => out.extend(other.to_uppercase()),
    }
}

/// The text that two names share when the office takes them for the same name: the letters of
/// each character that [`push_comparison_letters`] gives.
#[must_use]
pub fn uppercase_name(name: &str) -> String {
    let mut uppercased = String::with_capacity(name.len());
    for character in name.chars() {
        push_comparison_letters(character, &mut uppercased);
    }
    uppercased
}

/// Whether the office takes `left` and `right` for the same name, which it does when
/// [`uppercase_name`] gives the same text for both.
#[must_use]
pub fn is_same_name(left: &str, right: &str) -> bool {
    if left.is_ascii() && right.is_ascii() {
        return left.eq_ignore_ascii_case(right);
    }
    left == right || uppercase_name(left) == uppercase_name(right)
}

#[cfg(test)]
mod tests {
    use super::{is_same_name, uppercase_name};

    #[test]
    fn names_match_as_the_office_matches_them() {
        // Each pair is one that the office was observed to take for the same name or not.
        for (left, right) in [
            ("Ä", "ä"),
            ("é", "É"),
            ("Istanbul", "ıstanbul"),
            ("Σ", "ς"),
            ("ﬁ", "FI"),
            ("ß", "ẞ"),
            ("ſ", "s"),
            ("ᾳ", "ᾼ"),
            ("ǆ", "ǅ"),
            ("ŉ", "ʼN"),
        ] {
            assert!(is_same_name(left, right), "{left} and {right}");
        }
        for (left, right) in [
            ("Straße", "STRASSE"),
            ("ß", "ss"),
            ("\u{212a}", "k"),
            ("\u{212b}", "å"),
            ("a", "b"),
        ] {
            assert!(!is_same_name(left, right), "{left} and {right}");
        }
    }

    #[test]
    fn names_agree_with_the_observed_table() {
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

    #[test]
    fn an_uppercased_name_is_in_upper_case() {
        assert_eq!(uppercase_name("Straße"), "STRAßE");
        assert_eq!(uppercase_name("sheet1"), "SHEET1");
    }
}
