//! `sheetrs/personal-data`: personal data that the cells hold, found by patterns that a check digit or a header confirms.

use std::collections::HashMap;

use sheetrs_core::{CellPos, ValueRef, Workbook};

use crate::groups::report;
use crate::{Config, Rule, RuleId, Severity, Violation};

/// What a cell can hold that `sheetrs/personal-data` reports, with what it is called in a message and how serious it is.
#[derive(Clone, Copy, PartialEq, Eq, Hash, PartialOrd, Ord)]
enum Kind {
    Card,
    Iban,
    Email,
    Network,
    Phone,
    Identity,
    Header,
}

impl Kind {
    fn label(self) -> &'static str {
        match self {
            Self::Card => "payment card number",
            Self::Iban => "IBAN",
            Self::Email => "email address",
            Self::Network => "IP or MAC address",
            Self::Phone => "phone number",
            Self::Identity => "identity number",
            Self::Header => "header of a column of personal data",
        }
    }

    fn severity(self) -> Severity {
        match self {
            Self::Card | Self::Iban => Severity::Weakness,
            _ => Severity::Observation,
        }
    }
}

/// `sheetrs/personal-data`: personal data in the cells, a constant or a result, in visible and hidden rows and columns. It
/// reports, by sheet and kind, the boxes of touching cells: an email address, a payment card number (13 to 19
/// digits, with spaces or hyphens, that pass the Luhn check), an `IBAN` (the check digits pass modulo 97), an IP or
/// MAC address, a phone number (with a `+` or with separators, 7 to 15 digits), an identity number (6 to 12 digits,
/// only in a column whose header holds one of `pii_identity_headers`) and the header of a column that has values
/// and holds one of `pii_personal_headers`. A card number and an `IBAN` are a weakness and the rest an observation.
/// The message gives the kind and the range and never the value. The source of the check of the same name gives no
/// patterns, so the rule is a rule of the project.
pub struct PersonalData;

impl Rule for PersonalData {
    fn id(&self) -> RuleId {
        "sheetrs/personal-data"
    }

    fn check(&mut self, workbook: &Workbook, config: &Config, found: &mut Vec<Violation>) {
        let mut by_kind: HashMap<Kind, Vec<(usize, CellPos)>> = HashMap::new();
        for (sheet, view) in workbook.sheets().enumerate() {
            let config = config.of(view.name());
            let mut headers: HashMap<u32, (u32, String)> = HashMap::new();
            let mut below: HashMap<u32, bool> = HashMap::new();
            let cells: Vec<_> = view.cells().collect();
            for (pos, cell) in &cells {
                if let ValueRef::Text(text) = cell.value
                    && headers.get(&pos.col).is_none_or(|(row, _)| pos.row < *row)
                {
                    headers.insert(pos.col, (pos.row, fold(text)));
                }
            }
            for (pos, _) in &cells {
                if headers.get(&pos.col).is_some_and(|(row, _)| pos.row > *row) {
                    below.insert(pos.col, true);
                }
            }
            for (pos, cell) in cells {
                let header = headers.get(&pos.col);
                let is_header = header.is_some_and(|(row, _)| *row == pos.row);
                let kind = match cell.value {
                    ValueRef::Text(text) => header_kind(&fold(text), config)
                        .filter(|_| is_header && below.contains_key(&pos.col))
                        .or_else(|| text_kind(text))
                        .or_else(|| identity(text, header, config).then_some(Kind::Identity)),
                    ValueRef::Number(number) => whole_digits(number)
                        .filter(|digits| identity(digits, header, config))
                        .map(|_| Kind::Identity),
                    _ => None,
                };
                if let Some(kind) = kind {
                    by_kind.entry(kind).or_default().push((sheet, pos));
                }
            }
        }
        let mut kinds: Vec<_> = by_kind.into_iter().collect();
        kinds.sort_by_key(|(kind, _)| *kind);
        for (kind, cells) in kinds {
            report(found, self.id(), kind.severity(), &cells, |place| {
                format!("Possible {} in range: {place}", kind.label())
            });
        }
    }
}

/// The text in lower case without the accents of Spanish, for comparing it with the words of the headers.
fn fold(text: &str) -> String {
    text.chars()
        .flat_map(char::to_lowercase)
        .map(|character| match character {
            'á' => 'a',
            'é' => 'e',
            'í' => 'i',
            'ó' => 'o',
            'ú' | 'ü' => 'u',
            'ñ' => 'n',
            other => other,
        })
        .collect()
}

/// The digits of a number that is whole and positive, as text.
fn whole_digits(number: f64) -> Option<String> {
    (number.fract() == 0.0 && (1.0..1e15).contains(&number)).then(|| format!("{number:.0}"))
}

/// The kind of personal data that a header names.
fn header_kind(header: &str, config: &Config) -> Option<Kind> {
    config
        .pii_personal_headers
        .iter()
        .chain(&config.pii_identity_headers)
        .any(|word| header.contains(word.as_str()))
        .then_some(Kind::Header)
}

/// Whether `text` is an identity number in a column whose header says so.
fn identity(text: &str, header: Option<&(u32, String)>, config: &Config) -> bool {
    let trimmed = text.trim();
    (6..=12).contains(&trimmed.len())
        && trimmed.bytes().all(|byte| byte.is_ascii_digit())
        && header.is_some_and(|(_, header)| {
            config
                .pii_identity_headers
                .iter()
                .any(|word| header.contains(word.as_str()))
        })
}

/// The kind of personal data that the text holds by itself.
fn text_kind(text: &str) -> Option<Kind> {
    let text = text.trim();
    if is_email(text) {
        Some(Kind::Email)
    } else if is_card(text) {
        Some(Kind::Card)
    } else if is_iban(text) {
        Some(Kind::Iban)
    } else if is_ip(text) || is_mac(text) {
        Some(Kind::Network)
    } else if is_phone(text) {
        Some(Kind::Phone)
    } else {
        None
    }
}

fn is_email(text: &str) -> bool {
    let Some((local, domain)) = text.split_once('@') else {
        return false;
    };
    let word = |part: &str| {
        !part.is_empty()
            && part.chars().all(|character| {
                character.is_alphanumeric() || matches!(character, '.' | '_' | '-' | '+')
            })
    };
    word(local)
        && !domain.contains('@')
        && word(domain)
        && domain.rsplit_once('.').is_some_and(|(name, tld)| {
            !name.is_empty() && tld.len() >= 2 && tld.chars().all(char::is_alphabetic)
        })
}

/// The digits of `text` when it is only digits with spaces or hyphens between groups.
fn grouped_digits(text: &str) -> Option<Vec<u32>> {
    let mut digits = Vec::new();
    let mut previous_separator = true;
    for character in text.chars() {
        match character {
            ' ' | '-' if !previous_separator => previous_separator = true,
            _ => {
                digits.push(character.to_digit(10)?);
                previous_separator = false;
            }
        }
    }
    (!previous_separator).then_some(digits)
}

fn is_card(text: &str) -> bool {
    let Some(digits) = grouped_digits(text) else {
        return false;
    };
    (13..=19).contains(&digits.len()) && luhn(&digits)
}

/// Whether the digits pass the Luhn check.
fn luhn(digits: &[u32]) -> bool {
    let sum: u32 = digits
        .iter()
        .rev()
        .enumerate()
        .map(|(index, digit)| {
            if index % 2 == 1 {
                let doubled = digit * 2;
                doubled / 10 + doubled % 10
            } else {
                *digit
            }
        })
        .sum();
    sum.is_multiple_of(10)
}

fn is_iban(text: &str) -> bool {
    let compact: String = text.chars().filter(|character| *character != ' ').collect();
    let bytes = compact.as_bytes();
    if !(15..=34).contains(&bytes.len())
        || !bytes[..2].iter().all(u8::is_ascii_uppercase)
        || !bytes[2..4].iter().all(u8::is_ascii_digit)
        || !bytes.iter().all(u8::is_ascii_alphanumeric)
    {
        return false;
    }
    let remainder =
        compact[4..]
            .chars()
            .chain(compact[..4].chars())
            .try_fold(0_u32, |remainder, character| {
                let value = character.to_digit(36)?;
                let digits = if value >= 10 { 100 } else { 10 };
                Some((remainder * digits + value) % 97)
            });
    remainder == Some(1)
}

fn is_ip(text: &str) -> bool {
    let parts: Vec<&str> = text.split('.').collect();
    parts.len() == 4
        && parts.iter().all(|part| {
            !part.is_empty()
                && part.len() <= 3
                && part.bytes().all(|byte| byte.is_ascii_digit())
                && part.parse::<u32>().is_ok_and(|octet| octet <= 255)
        })
}

fn is_mac(text: &str) -> bool {
    let separator = if text.contains(':') { ':' } else { '-' };
    let parts: Vec<&str> = text.split(separator).collect();
    parts.len() == 6
        && parts
            .iter()
            .all(|part| part.len() == 2 && part.bytes().all(|byte| byte.is_ascii_hexdigit()))
}

fn is_phone(text: &str) -> bool {
    let has_plus = text.starts_with('+');
    let separated = text.contains(' ') || text.contains('-') || text.contains('(');
    let body = text.trim_start_matches('+');
    (has_plus || separated)
        && body.chars().all(|character| {
            character.is_ascii_digit() || matches!(character, ' ' | '-' | '(' | ')')
        })
        && (7..=15).contains(&body.chars().filter(char::is_ascii_digit).count())
}

#[cfg(test)]
mod tests {
    use sheetrs_core::{Cell, Value};

    use super::*;
    use crate::Linter;

    fn found(cells: &[(u32, u32, Value)]) -> Vec<(Severity, String)> {
        let mut workbook = Workbook::new();
        let mut sheet = workbook.sheet_builder("Data");
        for (row, col, value) in cells {
            sheet
                .set(
                    CellPos {
                        row: *row,
                        col: *col,
                    },
                    &Cell {
                        value: value.clone(),
                        formula: None,
                        stale: false,
                    },
                )
                .expect("cell");
        }
        sheet.finish();
        Linter::default()
            .lint(&workbook)
            .violations()
            .iter()
            .filter(|violation| violation.rule == "sheetrs/personal-data")
            .map(|violation| (violation.severity, violation.message.clone()))
            .collect()
    }

    fn text(value: &str) -> Value {
        Value::Text(value.into())
    }

    #[test]
    fn an_email_is_reported_without_its_value() {
        let result = found(&[
            (0, 0, text("ana@example.com")),
            (1, 0, text("not an email@")),
        ]);
        assert_eq!(
            result,
            [(
                Severity::Observation,
                "Possible email address in range: A1".to_owned()
            )]
        );
    }

    #[test]
    fn a_card_needs_the_luhn_check_and_an_iban_the_modulo_97_check() {
        let result = found(&[
            (0, 0, text("4111 1111 1111 1111")),
            (1, 0, text("4111 1111 1111 1112")),
            (3, 0, text("GB82 WEST 1234 5698 7654 32")),
            (4, 0, text("GB82 WEST 1234 5698 7654 33")),
        ]);
        assert_eq!(
            result,
            [
                (
                    Severity::Weakness,
                    "Possible payment card number in range: A1".to_owned()
                ),
                (Severity::Weakness, "Possible IBAN in range: A4".to_owned()),
            ]
        );
    }

    #[test]
    fn addresses_of_a_network_and_phones_are_observations() {
        let result = found(&[
            (0, 0, text("192.168.0.10")),
            (1, 0, text("300.1.1.1")),
            (2, 0, text("00:1A:2B:3C:4D:5E")),
            (4, 0, text("+57 300 123 4567")),
            (5, 0, text("1234567")),
        ]);
        assert_eq!(
            result,
            [
                (
                    Severity::Observation,
                    "Possible IP or MAC address in range: A1".to_owned()
                ),
                (
                    Severity::Observation,
                    "Possible IP or MAC address in range: A3".to_owned()
                ),
                (
                    Severity::Observation,
                    "Possible phone number in range: A5".to_owned()
                ),
            ]
        );
    }

    #[test]
    fn an_identity_number_under_a_header_that_says_so_is_reported() {
        let with_header = found(&[
            (0, 0, text("Cédula")),
            (1, 0, Value::Number(1_023_456_789.0)),
            (2, 0, text("52123456")),
        ]);
        assert_eq!(
            with_header,
            [
                (
                    Severity::Observation,
                    "Possible identity number in range: A2:A3".to_owned()
                ),
                (
                    Severity::Observation,
                    "Possible header of a column of personal data in range: A1".to_owned()
                ),
            ]
        );
    }

    #[test]
    fn an_identity_number_without_a_header_that_says_so_is_not_reported() {
        let without = found(&[
            (0, 0, text("Monto")),
            (1, 0, Value::Number(1_023_456_789.0)),
        ]);
        assert_eq!(without, []);
    }
}
