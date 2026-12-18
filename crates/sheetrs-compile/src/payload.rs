//! The container of a compiled workbook: the manifest, the compiled form, the dependencies of its
//! formulas and, when the artifact carries it, the original workbook. It is what the executable holds after its own code.
//!
//! ```text
//! payload  = "SHRSCOMP" version:u16 count:u16 section*
//! section  = id:u8 method:u8 raw_length:u64 stored_length:u64 bytes
//! trailer  = payload payload_length:u64 "SHRSTRL1"
//! ```
//!
//! Numbers are little endian. `method` is 0 for stored bytes and 1 for deflate. The trailer is the
//! end of the executable, so a program finds its payload by reading the last sixteen bytes of
//! itself; for a WebAssembly module the trailer is the end of a custom section, which keeps the
//! module valid.

use std::io::{Read, Write};

use flate2::Compression;
use flate2::read::DeflateDecoder;
use flate2::write::DeflateEncoder;

use crate::Error;

const MAGIC: &[u8; 8] = b"SHRSCOMP";
const END: &[u8; 8] = b"SHRSTRL1";
/// The version of the container.
pub const VERSION: u16 = 1;

/// The sections of a payload.
const MANIFEST: u8 = 1;
const MODEL: u8 = 2;
const BOOK: u8 = 3;
const GRAPH: u8 = 4;

/// The format of the workbook that an artifact carries.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum BookFormat {
    /// An XLSX package.
    Xlsx,
    /// An ODS package.
    Ods,
    /// A delimited text file, with the name of its only sheet in the book.
    Csv,
}

impl BookFormat {
    fn code(self) -> u8 {
        match self {
            Self::Xlsx => 1,
            Self::Ods => 2,
            Self::Csv => 3,
        }
    }

    fn of_code(code: u8) -> Result<Self, Error> {
        match code {
            1 => Ok(Self::Xlsx),
            2 => Ok(Self::Ods),
            3 => Ok(Self::Csv),
            _ => Err(Error::Corrupt("a book format is unknown")),
        }
    }

    /// The format that a file extension names, without regard to case.
    #[must_use]
    pub fn of_extension(extension: &str) -> Option<Self> {
        match extension.to_ascii_lowercase().as_str() {
            "xlsx" | "xlsm" => Some(Self::Xlsx),
            "ods" => Some(Self::Ods),
            "csv" => Some(Self::Csv),
            _ => None,
        }
    }

    /// The extension a file of the format has.
    #[must_use]
    pub fn extension(self) -> &'static str {
        match self {
            Self::Xlsx => "xlsx",
            Self::Ods => "ods",
            Self::Csv => "csv",
        }
    }
}

/// The original workbook, as the file it was read from, and the name of its sheet when it has
/// only one.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Book {
    /// The format of the file.
    pub format: BookFormat,
    /// The name of the sheet of a delimited text file.
    pub sheet: String,
    /// The bytes of the file.
    pub bytes: Vec<u8>,
}

/// A part of a payload.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Section {
    /// The manifest, as JSON.
    Manifest,
    /// The compiled form of the workbook.
    Model,
    /// The dependencies between its formulas.
    Graph,
    /// The original workbook.
    Book,
}

/// What an artifact holds.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Payload {
    /// The text of the manifest.
    pub manifest: Vec<u8>,
    /// The compiled form of the workbook.
    pub model: Vec<u8>,
    /// The dependencies between the formulas of the compiled form, as `sheetrs-calc` writes them.
    /// A payload without them is read, and the dependencies are found from the formulas.
    pub graph: Option<Vec<u8>>,
    /// The original workbook, when the artifact is to write whole workbooks.
    pub book: Option<Book>,
}

fn section(out: &mut Vec<u8>, id: u8, bytes: &[u8], deflate: bool) -> Result<(), Error> {
    let stored = if deflate {
        let mut encoder = DeflateEncoder::new(Vec::new(), Compression::new(9));
        encoder.write_all(bytes)?;
        encoder.finish()?
    } else {
        bytes.to_vec()
    };
    out.push(id);
    out.push(u8::from(deflate));
    out.extend_from_slice(&(bytes.len() as u64).to_le_bytes());
    out.extend_from_slice(&(stored.len() as u64).to_le_bytes());
    out.extend_from_slice(&stored);
    Ok(())
}

impl Payload {
    /// The bytes of the payload.
    ///
    /// # Errors
    ///
    /// [`Error::Io`] when the compression fails.
    pub fn to_bytes(&self) -> Result<Vec<u8>, Error> {
        let mut out = Vec::new();
        out.extend_from_slice(MAGIC);
        out.extend_from_slice(&VERSION.to_le_bytes());
        let count = 2 + u16::from(self.graph.is_some()) + u16::from(self.book.is_some());
        out.extend_from_slice(&count.to_le_bytes());
        section(&mut out, MANIFEST, &self.manifest, true)?;
        section(&mut out, MODEL, &self.model, true)?;
        if let Some(graph) = &self.graph {
            section(&mut out, GRAPH, graph, true)?;
        }
        if let Some(book) = &self.book {
            let mut raw = vec![book.format.code()];
            raw.extend_from_slice(&(book.sheet.len() as u64).to_le_bytes());
            raw.extend_from_slice(book.sheet.as_bytes());
            raw.extend_from_slice(&book.bytes);
            // An XLSX or ODS package is deflated already; a text file is not.
            section(&mut out, BOOK, &raw, book.format == BookFormat::Csv)?;
        }
        Ok(out)
    }

    /// Reads a payload.
    ///
    /// # Errors
    ///
    /// [`Error::Corrupt`] when the bytes are not a payload of this version or are cut short, and
    /// [`Error::Io`] when a section does not inflate.
    pub fn from_bytes(bytes: &[u8]) -> Result<Self, Error> {
        let (mut manifest, mut model, mut graph, mut book) = (None, None, None, None);
        for (id, method, raw_length, stored) in sections(bytes)? {
            if !matches!(id, MANIFEST | MODEL | GRAPH | BOOK) {
                continue;
            }
            let raw = inflate(method, raw_length, stored)?;
            match id {
                MANIFEST => manifest = Some(raw),
                MODEL => model = Some(raw),
                GRAPH => graph = Some(raw),
                _ => book = Some(book_of(&raw)?),
            }
        }
        Ok(Self {
            manifest: manifest.ok_or(Error::Corrupt("no manifest"))?,
            model: model.ok_or(Error::Corrupt("no compiled form"))?,
            graph,
            book,
        })
    }

    /// One section of a payload, inflated, without inflating the others: `None` when the payload has
    /// none.
    ///
    /// # Errors
    ///
    /// As [`Payload::from_bytes`].
    pub fn section(bytes: &[u8], section: Section) -> Result<Option<Vec<u8>>, Error> {
        let id = match section {
            Section::Manifest => MANIFEST,
            Section::Model => MODEL,
            Section::Graph => GRAPH,
            Section::Book => BOOK,
        };
        sections(bytes)?
            .into_iter()
            .find(|(found, ..)| *found == id)
            .map(|(_, method, raw_length, stored)| inflate(method, raw_length, stored))
            .transpose()
    }

    /// The original workbook of a payload, when it carries one.
    ///
    /// # Errors
    ///
    /// As [`Payload::from_bytes`].
    pub fn book(bytes: &[u8]) -> Result<Option<Book>, Error> {
        Self::section(bytes, Section::Book)?
            .map(|raw| book_of(&raw))
            .transpose()
    }

    /// The manifest and the original workbook of a payload, without inflating the compiled form
    /// or the dependencies.
    ///
    /// # Errors
    ///
    /// As [`Payload::from_bytes`].
    pub fn manifest_and_book(bytes: &[u8]) -> Result<(Vec<u8>, Option<Book>), Error> {
        let (mut manifest, mut book) = (None, None);
        for (id, method, raw_length, stored) in sections(bytes)? {
            match id {
                MANIFEST => manifest = Some(inflate(method, raw_length, stored)?),
                BOOK => book = Some(book_of(&inflate(method, raw_length, stored)?)?),
                _ => {}
            }
        }
        Ok((manifest.ok_or(Error::Corrupt("no manifest"))?, book))
    }
}

/// A section as stored: its id, method, length once inflated and bytes.
type Stored<'a> = (u8, u8, u64, &'a [u8]);

fn sections(bytes: &[u8]) -> Result<Vec<Stored<'_>>, Error> {
    let head = bytes
        .strip_prefix(MAGIC.as_slice())
        .ok_or(Error::Corrupt("not a compiled workbook"))?;
    let (version, head) = head
        .split_first_chunk::<2>()
        .ok_or(Error::Corrupt("cut short"))?;
    if u16::from_le_bytes(*version) != VERSION {
        return Err(Error::Corrupt("another version of the container"));
    }
    let (count, mut rest) = head
        .split_first_chunk::<2>()
        .ok_or(Error::Corrupt("cut short"))?;
    let mut found = Vec::new();
    for _ in 0..u16::from_le_bytes(*count) {
        let (&[id, method], tail) = rest
            .split_first_chunk::<2>()
            .ok_or(Error::Corrupt("cut short"))?;
        let (raw_length, tail) = number(tail)?;
        let (stored_length, tail) = number(tail)?;
        let stored_length =
            usize::try_from(stored_length).map_err(|_| Error::Corrupt("a section is too long"))?;
        let (stored, tail) = tail
            .split_at_checked(stored_length)
            .ok_or(Error::Corrupt("cut short"))?;
        rest = tail;
        found.push((id, method, raw_length, stored));
    }
    Ok(found)
}

fn inflate(method: u8, raw_length: u64, stored: &[u8]) -> Result<Vec<u8>, Error> {
    let raw = match method {
        0 => stored.to_vec(),
        1 => {
            let mut raw = Vec::new();
            DeflateDecoder::new(stored)
                .take(raw_length)
                .read_to_end(&mut raw)?;
            raw
        }
        _ => return Err(Error::Corrupt("a method of compression is unknown")),
    };
    if raw.len() as u64 != raw_length {
        return Err(Error::Corrupt("a section has the wrong length"));
    }
    Ok(raw)
}

fn book_of(raw: &[u8]) -> Result<Book, Error> {
    let (&code, tail) = raw.split_first().ok_or(Error::Corrupt("cut short"))?;
    let (length, tail) = number(tail)?;
    let length = usize::try_from(length).map_err(|_| Error::Corrupt("a name is too long"))?;
    let (sheet, bytes) = tail
        .split_at_checked(length)
        .ok_or(Error::Corrupt("cut short"))?;
    Ok(Book {
        format: BookFormat::of_code(code)?,
        sheet: String::from_utf8(sheet.to_vec())
            .map_err(|_| Error::Corrupt("a name is not UTF-8"))?,
        bytes: bytes.to_vec(),
    })
}

fn number(bytes: &[u8]) -> Result<(u64, &[u8]), Error> {
    let (head, tail) = bytes
        .split_first_chunk::<8>()
        .ok_or(Error::Corrupt("cut short"))?;
    Ok((u64::from_le_bytes(*head), tail))
}

/// The end of an artifact: the payload, its length and the mark that tells a program it is there.
#[must_use]
pub fn trailer(payload: &[u8]) -> Vec<u8> {
    let mut out = payload.to_vec();
    out.extend_from_slice(&(payload.len() as u64).to_le_bytes());
    out.extend_from_slice(END);
    out
}

/// The name of the custom section that carries the payload of a WebAssembly artifact.
pub const WASM_SECTION: &str = "sheetrs.payload";

fn leb(out: &mut Vec<u8>, mut number: usize) {
    loop {
        let byte = u8::try_from(number & 0x7f).unwrap_or(0);
        number >>= 7;
        if number == 0 {
            out.push(byte);
            return;
        }
        out.push(byte | 0x80);
    }
}

/// An artifact: `runtime` followed by the payload. A WebAssembly module (it starts with `\0asm`)
/// gets the payload as a custom section, so the artifact is still a module that a host runs.
#[must_use]
pub fn artifact(runtime: &[u8], payload: &[u8]) -> Vec<u8> {
    let mut out = runtime.to_vec();
    if runtime.starts_with(b"\0asm") {
        let mut body = Vec::new();
        leb(&mut body, WASM_SECTION.len());
        body.extend_from_slice(WASM_SECTION.as_bytes());
        body.extend_from_slice(&trailer(payload));
        out.push(0);
        leb(&mut out, body.len());
        out.extend_from_slice(&body);
    } else {
        out.extend_from_slice(&trailer(payload));
    }
    out
}

/// Where the payload of an artifact is, given its last sixteen bytes and its size: the offset of
/// the first byte of the payload and its length, or `None` when the file carries none.
#[must_use]
pub fn locate(tail: &[u8; 16], size: u64) -> Option<(u64, u64)> {
    let (length, end) = tail.split_first_chunk::<8>()?;
    if end != END.as_slice() {
        return None;
    }
    let length = u64::from_le_bytes(*length);
    let start = size.checked_sub(16)?.checked_sub(length)?;
    Some((start, length))
}

/// Finds the payload at the end of `file`.
#[must_use]
pub fn payload_of(file: &[u8]) -> Option<&[u8]> {
    let tail: &[u8; 16] = file.last_chunk::<16>()?;
    let (start, length) = locate(tail, file.len() as u64)?;
    let start = usize::try_from(start).ok()?;
    file.get(start..start + usize::try_from(length).ok()?)
}

#[cfg(test)]
mod tests {
    use super::*;

    fn sample() -> Payload {
        Payload {
            manifest: b"{}".to_vec(),
            model: vec![7; 5000],
            graph: Some(vec![1, 2, 3]),
            book: Some(Book {
                format: BookFormat::Csv,
                sheet: "S".to_owned(),
                bytes: b"1,2\n3,4\n".to_vec(),
            }),
        }
    }

    #[test]
    fn a_payload_with_a_book_is_decoded_as_it_was_encoded() {
        let payload = sample();
        let bytes = payload.to_bytes().expect("encodes");
        assert_eq!(Payload::from_bytes(&bytes).expect("decodes"), payload);
    }

    #[test]
    fn a_payload_without_a_book_is_decoded_as_it_was_encoded() {
        let payload = Payload {
            book: None,
            ..sample()
        };
        let bytes = payload.to_bytes().expect("encodes");
        assert_eq!(Payload::from_bytes(&bytes).expect("decodes"), payload);
    }

    #[test]
    fn a_payload_cut_short_is_corrupt() {
        let bytes = sample().to_bytes().expect("encodes");
        for length in [0, 5, 12, bytes.len() - 1] {
            assert!(matches!(
                Payload::from_bytes(&bytes[..length]),
                Err(Error::Corrupt(_) | Error::Io(_))
            ));
        }
    }

    #[test]
    fn the_payload_of_an_artifact_is_found_after_the_runtime() {
        let payload = sample().to_bytes().expect("encodes");
        let file = artifact(b"\x7fELFcode", &payload);
        assert_eq!(payload_of(&file), Some(payload.as_slice()));
    }

    #[test]
    fn an_artifact_starts_with_the_runtime() {
        let payload = sample().to_bytes().expect("encodes");
        assert!(artifact(b"\x7fELFcode", &payload).starts_with(b"\x7fELFcode"));
    }

    #[test]
    fn a_runtime_without_a_payload_has_none() {
        assert_eq!(payload_of(b"\x7fELFcode"), None);
    }

    #[test]
    fn the_payload_follows_the_wasm_module_as_a_custom_section() {
        let payload = sample().to_bytes().expect("encodes");
        let module = b"\0asm\x01\0\0\0";
        let file = artifact(module, &payload);
        assert_eq!(payload_of(&file), Some(payload.as_slice()));
    }

    #[test]
    fn a_wasm_artifact_starts_with_the_module() {
        let payload = sample().to_bytes().expect("encodes");
        let module = b"\0asm\x01\0\0\0";
        assert!(artifact(module, &payload).starts_with(module));
    }

    #[test]
    fn the_first_byte_after_the_wasm_module_is_the_id_of_a_custom_section() {
        let payload = sample().to_bytes().expect("encodes");
        let module = b"\0asm\x01\0\0\0";
        assert_eq!(artifact(module, &payload)[module.len()], 0);
    }
}
