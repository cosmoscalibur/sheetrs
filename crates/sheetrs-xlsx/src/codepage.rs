//! The code pages of Windows (and of the Macintosh) that a VBA project may store its text in, from the public
//! mapping tables that `crates/sheetrs-testkit/oracle/gen_codepage_data.py` writes.

/// The table of each code page: the codes above 0x7F that it defines, in order, each as two bytes of the code and
/// two of the character, little endian.
const TABLES: [(u16, &[u8]); 14] = [
    (874, include_bytes!("../data/cp874.bin")),
    (932, include_bytes!("../data/cp932.bin")),
    (936, include_bytes!("../data/cp936.bin")),
    (949, include_bytes!("../data/cp949.bin")),
    (950, include_bytes!("../data/cp950.bin")),
    (1250, include_bytes!("../data/cp1250.bin")),
    (1251, include_bytes!("../data/cp1251.bin")),
    (1253, include_bytes!("../data/cp1253.bin")),
    (1254, include_bytes!("../data/cp1254.bin")),
    (1255, include_bytes!("../data/cp1255.bin")),
    (1256, include_bytes!("../data/cp1256.bin")),
    (1257, include_bytes!("../data/cp1257.bin")),
    (1258, include_bytes!("../data/cp1258.bin")),
    (10000, include_bytes!("../data/cp10000.bin")),
];

/// The table of `code_page`, when it is one of [`TABLES`].
fn table(code_page: u16) -> Option<&'static [u8]> {
    TABLES
        .iter()
        .find(|(number, _)| *number == code_page)
        .map(|(_, table)| *table)
}

/// The character of `code` in `table`, when the table defines it.
fn find(table: &[u8], code: u16) -> Option<char> {
    let count = table.len() / 4;
    let entry = |index: usize| u16::from_le_bytes([table[index * 4], table[index * 4 + 1]]);
    let (mut low, mut high) = (0, count);
    while low < high {
        let middle = usize::midpoint(low, high);
        match entry(middle).cmp(&code) {
            std::cmp::Ordering::Less => low = middle + 1,
            std::cmp::Ordering::Greater => high = middle,
            std::cmp::Ordering::Equal => {
                let character = u16::from_le_bytes([table[middle * 4 + 2], table[middle * 4 + 3]]);
                return char::from_u32(u32::from(character));
            }
        }
    }
    None
}

/// The text of `bytes` in `code_page`, or `None` when the code page has no table. A byte below 0x80 is that ASCII
/// character; a pair of bytes that the code page defines is its character, else a byte that it defines alone; a
/// byte that it does not define is U+FFFD.
pub(crate) fn decode(bytes: &[u8], code_page: u16) -> Option<String> {
    let table = table(code_page)?;
    let mut text = String::with_capacity(bytes.len());
    let mut at = 0;
    while let Some(&byte) = bytes.get(at) {
        if byte < 0x80 {
            text.push(char::from(byte));
            at += 1;
            continue;
        }
        let pair = bytes
            .get(at + 1)
            .and_then(|&next| find(table, (u16::from(byte) << 8) | u16::from(next)));
        if let Some(character) = pair {
            text.push(character);
            at += 2;
        } else {
            text.push(find(table, u16::from(byte)).unwrap_or('\u{FFFD}'));
            at += 1;
        }
    }
    Some(text)
}

#[cfg(test)]
mod tests {
    use super::decode;

    #[test]
    fn code_pages_decode_their_letters() {
        for (code_page, bytes, text) in [
            (
                1251_u16,
                &[0xCF, 0xF0, 0xE8, 0xE2, 0xE5, 0xF2][..],
                "Привет",
            ),
            (1250, &[0x8A, 0xEF], "Šď"),
            (1253, &[0xC1, 0xE2], "Αβ"),
            (932, &[0x93, 0xFA, 0x96, 0x7B, 0xB1], "日本ｱ"),
            (936, &[0xD6, 0xD0, 0xCE, 0xC4], "中文"),
            (949, &[0xC7, 0xD1, 0xB1, 0xDB], "한글"),
            (950, &[0xA4, 0xA4, 0xA4, 0xE5], "中文"),
            (10000, &[0x87], "á"),
        ] {
            assert_eq!(
                decode(bytes, code_page).as_deref(),
                Some(text),
                "{code_page}"
            );
        }
    }

    #[test]
    fn bytes_that_a_code_page_leaves_undefined_are_replaced() {
        assert_eq!(decode(&[0x98, b'a'], 1251).as_deref(), Some("\u{FFFD}a"));
        assert_eq!(decode(&[0x93], 932).as_deref(), Some("\u{FFFD}"));
    }

    #[test]
    fn a_code_page_without_a_table_gives_no_text() {
        assert_eq!(decode(&[0x80], 1252), None);
    }
}
