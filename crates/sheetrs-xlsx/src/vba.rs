//! The modules of a VBA project and their code, which is never run.
//!
//! The project is a compound file whose `VBA/dir` stream lists its modules; the code of each is
//! compressed in a stream of its own, after the offset that the `dir` stream gives.

const SIGNATURE: [u8; 8] = [0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1];
const END_OF_CHAIN: u32 = 0xFFFF_FFFE;
const FREE: u32 = 0xFFFF_FFFF;
const DIRECTORY_ENTRY_BYTES: usize = 128;
/// The text of a chunk of a compressed container is at most this long.
const CHUNK_TEXT_BYTES: usize = 4096;
/// The most text that a compressed `dir` stream may hold; real ones are a few kilobytes.
const MAX_TEXT_BYTES: usize = 1 << 24;

/// A module as the `dir` stream lists it.
struct ModuleRecord {
    name: String,
    /// The name of the stream that holds its code.
    stream: String,
    /// Where the compressed code starts in the stream.
    offset: usize,
}

/// What the `dir` stream says of a project.
struct Records {
    name: String,
    /// The code page of the texts of the project.
    code_page: u16,
    modules: Vec<ModuleRecord>,
}

/// The name of the project in `bytes` and its modules as its `dir` stream lists them, each with its
/// code; the code is empty when its stream is missing or cannot be read (as `LibreOffice` has it),
/// and for the modules after the first [`MAX_TEXT_BYTES`] of code of the project; `None` when the bytes are not a compound file that holds that
/// stream.
pub(crate) fn project(bytes: &[u8]) -> Option<(String, Vec<(String, String)>)> {
    let mut streams = Streams::open(bytes)?;
    let found = records(&decompress(&streams.read(&["VBA", "dir"])?)?)?;
    let mut total = 0_usize;
    let modules = found
        .modules
        .into_iter()
        .map(|module| {
            let text = (total < MAX_TEXT_BYTES)
                .then(|| streams.read(&["VBA", &module.stream]))
                .flatten()
                .and_then(|data| decompress(data.get(module.offset..)?))
                .unwrap_or_default();
            total = total.saturating_add(text.len());
            (module.name, decode(&text, found.code_page))
        })
        .collect();
    Some((found.name, modules))
}

/// The characters of Windows-1252 from 0x80 to 0x9F; the five bytes that it leaves undefined are
/// the control characters of the same number.
const WINDOWS_1252: [char; 32] = [
    '\u{20AC}', '\u{81}', '\u{201A}', '\u{192}', '\u{201E}', '\u{2026}', '\u{2020}', '\u{2021}',
    '\u{2C6}', '\u{2030}', '\u{160}', '\u{2039}', '\u{152}', '\u{8D}', '\u{17D}', '\u{8F}',
    '\u{90}', '\u{2018}', '\u{2019}', '\u{201C}', '\u{201D}', '\u{2022}', '\u{2013}', '\u{2014}',
    '\u{2DC}', '\u{2122}', '\u{161}', '\u{203A}', '\u{153}', '\u{9D}', '\u{17E}', '\u{178}',
];

/// The text of `bytes` in the code page `code_page`: UTF-8 for 65001, Windows-1252 for 1252, the
/// table of the code page for those that [`crate::codepage::decode`] has, and Latin-1 for any other.
fn decode(bytes: &[u8], code_page: u16) -> String {
    match code_page {
        65_001 => String::from_utf8_lossy(bytes).into_owned(),
        1252 => bytes
            .iter()
            .map(|byte| match byte {
                0x80..=0x9F => WINDOWS_1252[usize::from(byte - 0x80)],
                _ => char::from(*byte),
            })
            .collect(),
        _ => crate::codepage::decode(bytes, code_page)
            .unwrap_or_else(|| bytes.iter().copied().map(char::from).collect()),
    }
}

/// The text of a compressed container: a run of chunks, each of at most 4096 bytes of text that
/// is stored as it is or as tokens that copy what came before.
fn decompress(container: &[u8]) -> Option<Vec<u8>> {
    if *container.first()? != 1 {
        return None;
    }
    let mut out = Vec::new();
    let mut at = 1;
    while at < container.len() {
        let header = usize::from(le_u16(container, at)?);
        let end = at.checked_add((header & 0x0FFF) + 3)?.min(container.len());
        let body = container.get(at + 2..end)?;
        at = end;
        if header & 0x8000 == 0 {
            out.extend_from_slice(body);
        } else {
            expand(body, &mut out)?;
        }
        if out.len() > MAX_TEXT_BYTES {
            return None;
        }
    }
    Some(out)
}

/// Appends to `out` the text of a chunk whose tokens are in `body`; a chunk holds at most 4096
/// bytes of text, whatever its tokens say.
fn expand(body: &[u8], out: &mut Vec<u8>) -> Option<()> {
    let chunk_start = out.len();
    let mut position = 0;
    while position < body.len() {
        let flags = *body.get(position)?;
        position += 1;
        for bit in 0..8 {
            if position >= body.len() {
                break;
            }
            if flags & (1 << bit) == 0 {
                if out.len() - chunk_start >= CHUNK_TEXT_BYTES {
                    return None;
                }
                out.push(*body.get(position)?);
                position += 1;
                continue;
            }
            let token = usize::from(le_u16(body, position)?);
            position += 2;
            // The number of bits that say how far back to copy grows with the text.
            let written = out.len() - chunk_start;
            let offset_bits = written.max(2).next_power_of_two().trailing_zeros().max(4);
            let length = (token & (0xFFFF >> offset_bits)) + 3;
            let offset = (token >> (16 - offset_bits)) + 1;
            for _ in 0..length {
                let source = out.len().checked_sub(offset)?;
                if source < chunk_start || out.len() - chunk_start >= CHUNK_TEXT_BYTES {
                    return None;
                }
                out.push(*out.get(source)?);
            }
        }
    }
    Some(())
}

/// The position after the record at `at`, which says its size.
fn skip_record(dir: &[u8], at: usize) -> Option<usize> {
    let size = usize::try_from(le_u32(dir, at + 2)?).ok()?;
    (at + 6).checked_add(size)
}

/// The project name, its code page and its modules in the records of a `dir` stream.
fn records(dir: &[u8]) -> Option<Records> {
    let mut name = String::new();
    let mut code_page = 1252;
    let mut modules: Vec<ModuleRecord> = Vec::new();
    let mut at = 0;
    while at < dir.len() {
        let id = le_u16(dir, at)?;
        let size = usize::try_from(le_u32(dir, at + 2)?).ok()?;
        let end = (at + 6).checked_add(size)?;
        let data = dir.get(at + 6..end)?;
        at = end;
        match id {
            0x0003 => code_page = le_u16(data, 0)?,
            0x0004 => name = String::from_utf8_lossy(data).into_owned(),
            0x0019 => {
                let module = String::from_utf8_lossy(data).into_owned();
                modules.push(ModuleRecord {
                    stream: module.clone(),
                    name: module,
                    offset: 0,
                });
            }
            // The name in UTF-16 replaces the one of the module just before it.
            0x0047 => {
                let units: Vec<u16> = (0..data.len() / 2)
                    .filter_map(|unit| le_u16(data, 2 * unit))
                    .collect();
                modules.last_mut()?.name = String::from_utf16_lossy(&units);
            }
            0x001A => modules.last_mut()?.stream = String::from_utf8_lossy(data).into_owned(),
            0x0031 => {
                modules.last_mut()?.offset = usize::try_from(le_u32(data, 0)?).ok()?;
            }
            // The version record is longer than its size says.
            0x0009 => at += 6 - size.min(6),
            // A control reference goes on after the size it gives.
            0x002F => {
                if le_u16(dir, at)? == 0x0016 {
                    at = skip_record(dir, at)?;
                    at = skip_record(dir, at)?;
                }
                at = skip_record(dir, at)?;
            }
            0x0010 => break,
            _ => {}
        }
    }
    // A module listed twice is one module, and a project without a name is the one called
    // `Standard`.
    let mut seen = std::collections::HashSet::new();
    modules.retain(|module| seen.insert(module.name.clone()));
    if name.is_empty() {
        "Standard".clone_into(&mut name);
    }
    Some(Records {
        name,
        code_page,
        modules,
    })
}

fn le_u16(bytes: &[u8], at: usize) -> Option<u16> {
    Some(u16::from_le_bytes(bytes.get(at..at + 2)?.try_into().ok()?))
}

fn le_u32(bytes: &[u8], at: usize) -> Option<u32> {
    Some(u32::from_le_bytes(bytes.get(at..at + 4)?.try_into().ok()?))
}

/// The streams of a compound file, with its directory read once.
struct Streams<'a> {
    bytes: &'a [u8],
    file: Compound<'a>,
    entries: Vec<Entry>,
    /// The mini stream, read when a small stream is first asked for.
    mini: Option<Mini>,
}

impl<'a> Streams<'a> {
    /// The streams of the compound file at `bytes`; `None` when it is not one.
    fn open(bytes: &'a [u8]) -> Option<Self> {
        let file = Compound::new(bytes)?;
        let directory = file.chain(le_u32(bytes, 48)?)?;
        let (entries, _) = directory.as_chunks::<DIRECTORY_ENTRY_BYTES>();
        let entries = entries
            .iter()
            .map(|entry| Entry::new(entry))
            .collect::<Option<_>>()?;
        Some(Self {
            bytes,
            file,
            entries,
            mini: None,
        })
    }

    /// The stream at `path`, a list of names from the root, compared without regard to case.
    fn read(&mut self, path: &[&str]) -> Option<Vec<u8>> {
        let mut entry = self.entries.first()?;
        for name in path {
            entry = sibling(&self.entries, entry.child, name)?;
        }
        if entry.kind != 2 {
            return None;
        }
        let (start, size) = (entry.start, usize::try_from(entry.size).ok()?);
        let data = if size >= self.file.cutoff {
            self.file.chain(start)?
        } else {
            if self.mini.is_none() {
                let root = self.entries.first()?.start;
                self.mini = Some(Mini::new(&self.file, root, le_u32(self.bytes, 60)?)?);
            }
            self.mini.as_ref()?.chain(start)?
        };
        data.get(..size).map(<[u8]>::to_vec)
    }
}

/// The entry called `name` among the siblings whose tree starts at `first`.
fn sibling<'a>(entries: &'a [Entry], first: u32, name: &str) -> Option<&'a Entry> {
    let wanted = name.to_uppercase();
    let mut pending = vec![first];
    let mut visited = 0;
    while let Some(index) = pending.pop() {
        if index == FREE {
            continue;
        }
        visited += 1;
        if visited > entries.len() {
            return None;
        }
        let entry = entries.get(usize::try_from(index).ok()?)?;
        if entry.name.to_uppercase() == wanted {
            return Some(entry);
        }
        pending.push(entry.left);
        pending.push(entry.right);
    }
    None
}

/// The sectors of a compound file and the table that chains them.
struct Compound<'a> {
    bytes: &'a [u8],
    sector_bytes: usize,
    mini_sector_bytes: usize,
    /// The size from which a stream has sectors of its own instead of mini sectors.
    cutoff: usize,
    fat: Vec<u32>,
}

impl<'a> Compound<'a> {
    fn new(bytes: &'a [u8]) -> Option<Self> {
        if bytes.get(..8)? != SIGNATURE {
            return None;
        }
        // Sectors are 512 or 4096 bytes and mini sectors 64.
        let sector_shift = le_u16(bytes, 30).filter(|shift| matches!(shift, 9 | 12))?;
        let mini_shift = le_u16(bytes, 32).filter(|shift| *shift == 6)?;
        let mut file = Self {
            bytes,
            sector_bytes: 1_usize << sector_shift,
            mini_sector_bytes: 1_usize << mini_shift,
            cutoff: usize::try_from(le_u32(bytes, 56)?).ok()?,
            fat: Vec::new(),
        };
        // The sectors of the allocation table are listed in the header and then in a chain.
        let mut listed: Vec<u32> = (0..109)
            .filter_map(|index| le_u32(bytes, 76 + 4 * index))
            .filter(|index| *index != FREE)
            .collect();
        let mut next = le_u32(bytes, 68)?;
        let sectors_in_file = bytes.len() / file.sector_bytes;
        let mut lists = std::collections::HashSet::new();
        while next != END_OF_CHAIN && next != FREE {
            // A list that comes round again, or more sectors than the file has, is a lie.
            if !lists.insert(next) || listed.len() > sectors_in_file {
                return None;
            }
            let list = file.sector(next)?;
            let entries = file.sector_bytes / 4 - 1;
            listed.extend(
                (0..entries)
                    .filter_map(|index| le_u32(list, 4 * index))
                    .filter(|index| *index != FREE),
            );
            next = le_u32(list, 4 * entries)?;
        }
        if listed.len() > sectors_in_file {
            return None;
        }
        for index in listed {
            let data = file.sector(index)?;
            let entries: Vec<u32> = (0..file.sector_bytes / 4)
                .filter_map(|entry| le_u32(data, 4 * entry))
                .collect();
            file.fat.extend(entries);
        }
        Some(file)
    }

    fn sector(&self, index: u32) -> Option<&'a [u8]> {
        let start = (usize::try_from(index).ok()? + 1).checked_mul(self.sector_bytes)?;
        self.bytes.get(start..start.checked_add(self.sector_bytes)?)
    }

    /// The bytes of the sectors that follow one another from `first`.
    fn chain(&self, first: u32) -> Option<Vec<u8>> {
        let mut data = Vec::new();
        let mut current = first;
        let mut steps = 0;
        while current != END_OF_CHAIN && current != FREE {
            data.extend_from_slice(self.sector(current)?);
            current = *self.fat.get(usize::try_from(current).ok()?)?;
            steps += 1;
            if steps > self.fat.len() {
                return None;
            }
        }
        Some(data)
    }
}

/// The mini stream, which holds the streams too small for sectors of their own.
struct Mini {
    stream: Vec<u8>,
    sector_bytes: usize,
    fat: Vec<u32>,
}

impl Mini {
    fn new(file: &Compound<'_>, start: u32, first_fat_sector: u32) -> Option<Self> {
        let table = file.chain(first_fat_sector)?;
        Some(Self {
            stream: file.chain(start)?,
            sector_bytes: file.mini_sector_bytes,
            fat: (0..table.len() / 4)
                .filter_map(|entry| le_u32(&table, 4 * entry))
                .collect(),
        })
    }

    fn chain(&self, first: u32) -> Option<Vec<u8>> {
        let mut data = Vec::new();
        let mut current = first;
        let mut steps = 0;
        while current != END_OF_CHAIN && current != FREE {
            let start = usize::try_from(current)
                .ok()?
                .checked_mul(self.sector_bytes)?;
            data.extend_from_slice(
                self.stream
                    .get(start..start.checked_add(self.sector_bytes)?)?,
            );
            current = *self.fat.get(usize::try_from(current).ok()?)?;
            steps += 1;
            if steps > self.fat.len() {
                return None;
            }
        }
        Some(data)
    }
}

/// An entry of the directory of a compound file.
struct Entry {
    name: String,
    kind: u8,
    left: u32,
    right: u32,
    child: u32,
    start: u32,
    size: u64,
}

impl Entry {
    fn new(bytes: &[u8]) -> Option<Self> {
        let length = usize::from(le_u16(bytes, 64)?).saturating_sub(2).min(64);
        let units: Vec<u16> = (0..length / 2)
            .filter_map(|unit| le_u16(bytes, 2 * unit))
            .collect();
        Some(Self {
            name: String::from_utf16_lossy(&units),
            kind: *bytes.get(66)?,
            left: le_u32(bytes, 68)?,
            right: le_u32(bytes, 72)?,
            child: le_u32(bytes, 76)?,
            start: le_u32(bytes, 116)?,
            size: u64::from(le_u32(bytes, 120)?),
        })
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_token_copies_earlier_bytes() {
        // `abc` as literals, then a copy of six bytes from three back.
        let container = [0x01, 0x05, 0xB0, 0x08, b'a', b'b', b'c', 0x03, 0x20];
        assert_eq!(decompress(&container), Some(b"abcabcabc".to_vec()));
    }

    #[test]
    fn an_uncompressed_chunk_is_copied() {
        let container = [0x01, 0x02, 0x30, b'a', b'b', b'c'];
        assert_eq!(decompress(&container), Some(b"abc".to_vec()));
    }

    #[test]
    fn token_past_4096_chunk_refused() {
        // `a`, then copies of 4098 bytes from one back.
        let mut container = vec![0x01, 0x0F, 0xB0, 0xFE, b'a'];
        for _ in 0..7 {
            container.extend_from_slice(&[0xFF, 0x0F]);
        }
        assert_eq!(decompress(&container), None);
    }

    #[test]
    fn impossible_sectors_header_refused() {
        let mut file = vec![0_u8; 1024];
        file[..8].copy_from_slice(&SIGNATURE);
        file[30] = 63;
        file[32] = 6;
        assert_eq!(project(&file), None);
        file[30] = 9;
        file[32] = 63;
        assert_eq!(project(&file), None);
        file[30] = 0;
        file[32] = 6;
        assert_eq!(project(&file), None);
    }

    #[test]
    fn looping_sector_list_refused() {
        let mut file = vec![0_u8; 1024];
        file[..8].copy_from_slice(&SIGNATURE);
        file[30] = 9;
        file[32] = 6;
        // The first list is the sector 0, whose last entry names the sector 0 again.
        file[68..72].copy_from_slice(&0_u32.to_le_bytes());
        file[1020..1024].copy_from_slice(&0_u32.to_le_bytes());
        assert_eq!(project(&file), None);
    }

    #[test]
    fn text_that_is_not_compressed_has_no_records() {
        assert_eq!(decompress(b"abc"), None);
    }

    #[test]
    fn text_that_is_not_a_container_has_no_project() {
        assert_eq!(project(b"not a compound file"), None);
    }
}
