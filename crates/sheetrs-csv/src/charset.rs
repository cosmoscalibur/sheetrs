//! The character sets that the text filter reads and writes, by the codes it takes (`76`, `12`,
//! `1`, `11` and `65535`): what bytes of each become, and the bytes of each character.

use std::borrow::Cow;

/// A character set of the text of a file.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Charset {
    /// UTF-8 (the filter's code 76, and 0 for the system, which is UTF-8 in the oracle).
    Utf8,
    /// ISO 8859-1: every byte is the character of its number (code 12).
    Latin1,
    /// Windows 1252 (code 1): the bytes 0x80 to 0x9F are the characters of the table, and the
    /// five that the table leaves undefined are U+F181, U+F18D, U+F18F, U+F190 and U+F19D.
    Windows1252,
    /// ASCII (code 11): read as [`Charset::Windows1252`], and written with the characters below
    /// 0x80 only.
    Ascii,
    /// UTF-16 (code 65535): a byte order mark of either order says which, and without one the
    /// order is little endian; a file that starts with the byte order mark of UTF-8 is UTF-8.
    Utf16,
}

impl Charset {
    /// The code that the text filter takes for the set.
    #[must_use]
    pub const fn code(self) -> u32 {
        match self {
            Self::Utf8 => 76,
            Self::Latin1 => 12,
            Self::Windows1252 => 1,
            Self::Ascii => 11,
            Self::Utf16 => 65_535,
        }
    }
}

const WINDOWS_1252: [char; 32] = [
    '\u{20ac}', '\u{f181}', '\u{201a}', '\u{192}', '\u{201e}', '\u{2026}', '\u{2020}', '\u{2021}',
    '\u{2c6}', '\u{2030}', '\u{160}', '\u{2039}', '\u{152}', '\u{f18d}', '\u{17d}', '\u{f18f}',
    '\u{f190}', '\u{2018}', '\u{2019}', '\u{201c}', '\u{201d}', '\u{2022}', '\u{2013}', '\u{2014}',
    '\u{2dc}', '\u{2122}', '\u{161}', '\u{203a}', '\u{153}', '\u{f19d}', '\u{17e}', '\u{178}',
];

/// The text of `bytes` in `charset`. Bytes that are not valid in UTF-8 and the halves of a
/// surrogate pair that are alone are the replacement character.
pub(crate) fn decode(bytes: &[u8], charset: Charset) -> Cow<'_, str> {
    match charset {
        Charset::Utf8 => String::from_utf8_lossy(bytes),
        Charset::Latin1 => Cow::Owned(bytes.iter().map(|byte| char::from(*byte)).collect()),
        Charset::Windows1252 | Charset::Ascii => Cow::Owned(
            bytes
                .iter()
                .map(|byte| match byte {
                    0x80..=0x9f => WINDOWS_1252[usize::from(byte - 0x80)],
                    other => char::from(*other),
                })
                .collect(),
        ),
        Charset::Utf16 => {
            if bytes.starts_with(&[0xef, 0xbb, 0xbf]) {
                return String::from_utf8_lossy(bytes);
            }
            let (big, body) = match bytes {
                [0xfe, 0xff, rest @ ..] => (true, rest),
                [0xff, 0xfe, rest @ ..] => (false, rest),
                other => (false, other),
            };
            let units = body.as_chunks::<2>().0.iter().map(|pair| {
                if big {
                    u16::from_be_bytes([pair[0], pair[1]])
                } else {
                    u16::from_le_bytes([pair[0], pair[1]])
                }
            });
            Cow::Owned(
                char::decode_utf16(units)
                    .map(|unit| unit.unwrap_or('\u{fffd}'))
                    .collect(),
            )
        }
    }
}

/// The byte of `character` in a set of one byte for each character; `None` when the set has no
/// byte for it, and for the sets of more bytes.
pub(crate) fn byte_of(character: char, charset: Charset) -> Option<u8> {
    let code = u32::from(character);
    if let (Charset::Ascii | Charset::Latin1 | Charset::Windows1252, 0xf100..=0xf1ff) =
        (charset, code)
    {
        return u8::try_from(code - 0xf100).ok();
    }
    match charset {
        Charset::Ascii => u8::try_from(code).ok().filter(u8::is_ascii),
        Charset::Latin1 => u8::try_from(code).ok(),
        Charset::Windows1252 => match u8::try_from(code) {
            Ok(byte) if !(0x80..=0x9f).contains(&byte) => Some(byte),
            _ => WINDOWS_1252
                .iter()
                .position(|candidate| *candidate == character)
                .and_then(|at| u8::try_from(at + 0x80).ok()),
        },
        Charset::Utf8 | Charset::Utf16 => None,
    }
}
