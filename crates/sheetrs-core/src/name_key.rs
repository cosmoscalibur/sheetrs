//! How the office tells two names of sheets, or of defined names, apart.

/// The text that two names share when the office takes them for the same name: each character in
/// upper case as Unicode gives it (a character can become several, as `ﬁ` becomes `FI`), except
/// `ß`, which becomes `ẞ` and so does not match `SS`.
#[must_use]
pub fn folded_name(name: &str) -> String {
    let mut folded = String::with_capacity(name.len());
    for character in name.chars() {
        match character {
            'ß' => folded.push('ẞ'),
            other => folded.extend(other.to_uppercase()),
        }
    }
    folded
}

/// Whether the office takes `left` and `right` for the same name, which it does when they are
/// the same once folded by [`folded_name`].
#[must_use]
pub fn same_name(left: &str, right: &str) -> bool {
    if left.is_ascii() && right.is_ascii() {
        return left.eq_ignore_ascii_case(right);
    }
    left == right || folded_name(left) == folded_name(right)
}

#[cfg(test)]
mod tests {
    use super::{folded_name, same_name};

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
            assert!(same_name(left, right), "{left} and {right}");
        }
        for (left, right) in [
            ("Straße", "STRASSE"),
            ("ß", "ss"),
            ("\u{212a}", "k"),
            ("\u{212b}", "å"),
            ("a", "b"),
        ] {
            assert!(!same_name(left, right), "{left} and {right}");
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
                assert_eq!(same_name(name, other), found == "yes", "{name} and {other}");
                checked += 1;
            }
        }
        assert!(checked > 0);
    }

    #[test]
    fn a_folded_name_is_in_upper_case() {
        assert_eq!(folded_name("Straße"), "STRAẞE");
        assert_eq!(folded_name("sheet1"), "SHEET1");
    }
}
