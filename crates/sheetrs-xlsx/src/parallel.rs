//! A worksheet reader that parses blocks of rows on several threads.
//!
//! One thread inflates the part and cuts it at row starts; workers parse the blocks into
//! partial sheets that are appended in order as they arrive, so that only the blocks being parsed
//! and those waiting for an earlier one are in memory besides the sheet. A row without its `r`
//! attribute would lose the count of the rows before it, so a part with such a row is left to the
//! sequential reader, as is a part whose blocks are not plain (see `plain_block`) or whose XML is
//! not well-formed.

use std::collections::BTreeMap;
use std::io::Read;
use std::sync::Arc;
use std::sync::Mutex;
use std::sync::atomic::{AtomicUsize, Ordering};
use std::sync::mpsc::{channel, sync_channel};
use std::thread;

use sheetrs_core::{AbsorbError, Frame, SheetBuilder, Workbook};
use zip::result::ZipError;

use crate::Error;
use crate::columns;
use crate::worksheet::{ReadMode, ValueContext, parse_worksheet as parse_sequentially};

/// A block to read: its place, its bytes and the columns of the sheet that have a cell style.
type Job = (usize, Vec<u8>, Arc<[(u32, u32)]>);

/// A block's index and what parsing it gave: its cells as a workbook, and the part around them.
type Block = (usize, Result<(Workbook, Frame), Error>);

/// How many worksheets were read in blocks, for the tests to tell that one was.
pub(crate) static READ_IN_BLOCKS: AtomicUsize = AtomicUsize::new(0);

/// Bytes of inflated XML a block holds, roughly.
const BLOCK_BYTES: usize = 1 << 20;

/// Why the blocks stopped being appended.
enum Stop {
    /// Two blocks held a cell at the same address.
    Overlap,
    /// A block is not plain XML: only a read in one piece gives what `LibreOffice` reads.
    Unplain,
    /// A block could not be read or does not fit the tables.
    Failed(Error),
}

/// Where the reading of the blocks stands: the frame of the part so far, the next block to
/// append and the blocks that came before it, and what stopped the reading, if anything did.
struct Assembly<'a, 'b> {
    sheet: &'a mut SheetBuilder<'b>,
    frame: Frame,
    next: usize,
    waiting: BTreeMap<usize, Result<(Workbook, Frame), Error>>,
    stopped: Option<Stop>,
}

impl Assembly<'_, '_> {
    /// Takes in a block that arrived and appends it, and those that waited for it, when it is the
    /// next one.
    fn arrived(&mut self, (index, outcome): Block) {
        self.waiting.insert(index, outcome);
        while self.stopped.is_none()
            && let Some(outcome) = self.waiting.remove(&self.next)
        {
            self.next += 1;
            if let Err(error) = self.append(outcome) {
                self.stopped = Some(error);
            }
        }
    }

    /// Appends a block to the sheet.
    fn append(&mut self, outcome: Result<(Workbook, Frame), Error>) -> Result<(), Stop> {
        let (partial, block) = outcome.map_err(|error| match error {
            Error::Xml { .. } | Error::Malformed { .. } => Stop::Unplain,
            other => Stop::Failed(other),
        })?;
        if self.frame.head.is_empty() {
            self.frame.head = block.head;
        }
        if !block.tail.is_empty() {
            self.frame.tail = block.tail;
        }
        self.frame.prefixed |= block.prefixed;
        let part_sheet = partial
            .sheet("")
            .expect("a block parser publishes its sheet");
        match self.sheet.absorb(&part_sheet) {
            Ok(()) => Ok(()),
            Err(AbsorbError::Overlap) => Err(Stop::Overlap),
            Err(AbsorbError::Limit(limit)) => Err(Stop::Failed(limit.into())),
        }
    }
}

/// Returns the part around the cells, or `None` when two blocks hold a cell at the same
/// address (which only a sequential read resolves) or a row has no `r` attribute.
pub(crate) fn parse_worksheet<R: Read>(
    mut source: R,
    sheet: &mut SheetBuilder<'_>,
    context: &ValueContext<'_>,
    part: &str,
    workers: usize,
) -> Result<Option<Frame>, Error> {
    let (job_sender, job_receiver) = sync_channel::<Job>(workers * 2);
    let job_receiver = Mutex::new(job_receiver);
    let job_receiver = &job_receiver;
    let (result_sender, result_receiver) = channel::<Block>();
    // What a cell with `s="0"` is recorded by (see `record_style`).
    let default = &sheet.default_cell_style().clone();
    let zero = &sheet.cell_style(0).cloned();
    thread::scope(move |scope| {
        for _ in 0..workers {
            let result_sender = result_sender.clone();
            scope.spawn(move || {
                loop {
                    let job = job_receiver
                        .lock()
                        .ok()
                        .and_then(|receiver| receiver.recv().ok());
                    let Some((index, bytes, styled)) = job else {
                        break;
                    };
                    let mut partial = Workbook::new();
                    partial.set_default_cell_style(default.clone());
                    partial.set_cell_styles(zero.iter().cloned().collect());
                    let mut builder = partial.sheet_builder("");
                    columns::expect_column_styles(&mut builder, &styled);
                    let outcome = parse_sequentially(
                        bytes.as_slice(),
                        &mut builder,
                        context,
                        part,
                        if index == 0 {
                            ReadMode::FirstBlock
                        } else {
                            ReadMode::NextBlock
                        },
                    );
                    builder.finish();
                    let outcome = outcome.map(|frame| (partial, frame));
                    if result_sender.send((index, outcome)).is_err() {
                        break;
                    }
                }
            });
        }
        drop(result_sender);

        let mut assembly = Assembly {
            sheet,
            frame: Frame::default(),
            next: 0,
            waiting: BTreeMap::new(),
            stopped: None,
        };
        let mut unaddressed = false;
        let mut sent = 0;
        let mut data_closed = false;
        // The first block holds the columns, whose styles the cells of the others depend on.
        let mut styled: Arc<[(u32, u32)]> = Arc::default();
        let produced = produce_blocks(&mut source, |index, block| {
            // The blocks that are done are appended while the next ones are cut.
            while let Ok(arrived) = result_receiver.try_recv() {
                assembly.arrived(arrived);
            }
            if assembly.stopped.is_some() {
                return false;
            }
            // A block after the one that closes `sheetData` is not inside it.
            if !rows_addressed(&block) || data_closed || !plain_block(&block, index) {
                unaddressed = true;
                return false;
            }
            data_closed = contains(&block, b"</sheetData>");
            sent += 1;
            if index == 0 {
                styled = columns::styled_columns(&String::from_utf8_lossy(&block)).into();
            }
            job_sender.send((index, block, Arc::clone(&styled))).is_ok()
        });
        drop(job_sender);
        for arrived in &result_receiver {
            assembly.arrived(arrived);
        }
        produced?;
        if unaddressed {
            return Ok(None);
        }
        match assembly.stopped {
            Some(Stop::Overlap | Stop::Unplain) => return Ok(None),
            Some(Stop::Failed(error)) => return Err(error),
            None => {}
        }
        debug_assert_eq!(assembly.next, sent);
        // A part whose first block has no `sheetData` that is read (the root is in another namespace)
        // has no rows to read in the blocks that follow.
        if assembly.frame.head.is_empty() {
            return Ok(None);
        }
        READ_IN_BLOCKS.fetch_add(1, Ordering::Relaxed);
        Ok(Some(assembly.frame))
    })
}

/// Whether every row that starts in `block` says which row it is: an `r` that is not the one that
/// stands for no `r` at all (`-1`), which a row takes from the rows before it.
fn rows_addressed(block: &[u8]) -> bool {
    let mut rest = block;
    while let Some(at) = memchr::memmem::find(rest, b"<row") {
        rest = &rest[at + 4..];
        match rest.first() {
            Some(b' ' | b'\t' | b'\n' | b'\r') => {
                let end = rest
                    .iter()
                    .position(|byte| *byte == b'>')
                    .unwrap_or(rest.len());
                let tag = &rest[..end];
                let named = |quote: u8| {
                    let at = tag.windows(4).position(|window| {
                        window[0].is_ascii_whitespace()
                            && window[1] == b'r'
                            && window[2] == b'='
                            && window[3] == quote
                    })?;
                    let value = &tag[at + 4..];
                    let length = value.iter().position(|byte| *byte == quote)?;
                    Some(String::from_utf8_lossy(&value[..length]).into_owned())
                };
                match named(b'"').or_else(|| named(b'\'')) {
                    // A reference to a character is read as the character, which this does not.
                    Some(value)
                        if !value.contains('&') && sheetrs_io::integer_prefix(&value) != -1 => {}
                    _ => return false,
                }
            }
            // `<row>` has no attributes, and `<rowBreaks` is another element.
            Some(b'>' | b'/') => return false,
            _ => {}
        }
    }
    true
}

fn contains(bytes: &[u8], needle: &[u8]) -> bool {
    memchr::memmem::find(bytes, needle).is_some()
}

/// The part of a block before the end of `sheetData`, which is what the cells are read from; the
/// tails of Excel (`extLst`, `mc:AlternateContent`) declare namespaces and are read one by one.
fn before_data_end(block: &[u8]) -> &[u8] {
    let end = memchr::memmem::find(block, b"</sheetData>").unwrap_or(block.len());
    &block[..end]
}

/// The text after each `<` of `bytes`, up to the next `<`.
fn after_lt(bytes: &[u8]) -> impl Iterator<Item = &[u8]> {
    let mut starts = memchr::memchr_iter(b'<', bytes).peekable();
    std::iter::from_fn(move || {
        let start = starts.next()?;
        let end = starts.peek().copied().unwrap_or(bytes.len());
        Some(&bytes[start + 1..end])
    })
}

/// Whether the text after a `<` opens an element whose name has a prefix: the text between `<`
/// and the first whitespace, `/` or `>` has a `:`.
fn opens_prefixed(piece: &[u8]) -> bool {
    if matches!(piece.first(), None | Some(b'/' | b'!' | b'?')) {
        return false;
    }
    let end = piece
        .iter()
        .position(|byte| byte.is_ascii_whitespace() || matches!(byte, b'/' | b'>'))
        .unwrap_or(piece.len());
    memchr::memchr(b':', &piece[..end]).is_some()
}

/// Whether a block can be read without what came before it: nothing in it is read by a prefix or
/// a declaration of a namespace (after the first block, which is read with its root), `sheetData`
/// does not start in it (after the first block), and its rows are not nested, which the cut at a
/// row start would split. A cut inside a comment or a CDATA section leaves a block that is not
/// well-formed, which fails and is read again in one piece.
fn plain_block(block: &[u8], index: usize) -> bool {
    let cells = before_data_end(block);
    let after_first = index > 0;
    if after_first
        // Also after the first `</sheetData>` of the block: a part that opens it again.
        && (contains(cells, b"xmlns") || contains(block, b"<sheetData"))
    {
        return false;
    }
    let mut depth = 0_i32;
    for piece in after_lt(cells) {
        if after_first && opens_prefixed(piece) {
            return false;
        }
        let named = |name: &[u8]| {
            piece.starts_with(name)
                && matches!(
                    piece.get(name.len()),
                    Some(b' ' | b'>' | b'/' | b'\t' | b'\n' | b'\r')
                )
        };
        if named(b"row") {
            // A row that starts inside a row, closed or not, is nested.
            if depth > 0 {
                return false;
            }
            let end = memchr::memchr(b'>', piece).unwrap_or(piece.len());
            if !piece[..end].ends_with(b"/") {
                depth += 1;
            }
        } else if named(b"/row") {
            depth -= 1;
        }
    }
    depth == 0
}

/// Reads `source` in blocks that end where a row starts and hands each to `send`, which
/// returns `false` when nobody is listening any more.
fn produce_blocks<R: Read>(
    source: &mut R,
    mut send: impl FnMut(usize, Vec<u8>) -> bool,
) -> Result<(), Error> {
    let mut carry: Vec<u8> = Vec::new();
    let mut index = 0;
    loop {
        let mut buffer = std::mem::take(&mut carry);
        let kept = buffer.len();
        buffer.resize(kept + BLOCK_BYTES, 0);
        let read = read_fully(source, buffer.get_mut(kept..).unwrap_or_default())
            .map_err(|error| Error::Zip(ZipError::Io(error)))?;
        buffer.truncate(kept + read);
        if read < BLOCK_BYTES {
            send(index, buffer);
            return Ok(());
        }
        match last_row_start(&buffer) {
            Some(cut) if cut > 0 => {
                carry = buffer.split_off(cut);
                if !send(index, buffer) {
                    return Ok(());
                }
                index += 1;
            }
            _ => carry = buffer,
        }
    }
}

fn read_fully<R: Read>(source: &mut R, mut buffer: &mut [u8]) -> std::io::Result<usize> {
    let mut total = 0;
    while !buffer.is_empty() {
        let read = source.read(buffer)?;
        if read == 0 {
            break;
        }
        total += read;
        buffer = buffer.get_mut(read..).unwrap_or_default();
    }
    Ok(total)
}

/// The offset of the last `<row ` or `<row>` in `bytes`.
fn last_row_start(bytes: &[u8]) -> Option<usize> {
    bytes
        .windows(5)
        .rposition(|window| window == b"<row " || window == b"<row>")
}

#[cfg(test)]
mod tests {
    use super::{plain_block, rows_addressed};

    const ROW: &str = r#"<row r="2"><c r="A2"><v>1</v></c></row>"#;

    #[test]
    fn names_with_a_prefix_or_a_declaration_after_the_first_block_are_not_plain() {
        for odd in [
            r#"<row r="2"><c r="A2"><v>1</v><x:ext><v>9</v></x:ext></c></row>"#,
            r#"<x:row r="2"><x:c r="A2"><x:v>1</x:v></x:c></x:row>"#,
            "<row r=\"2\"><x:c\tr=\"A2\"/></row>",
            r#"<row r="2"><x:c>1</x:c></row>"#,
            r#"<row r="2" xmlns="urn:other"><c r="A2"><v>1</v></c></row>"#,
            r#"<row r="2"><c r="A2"><x:ext xmlns:x="urn:other"><v>9</v></x:ext></c></row>"#,
        ] {
            assert!(!plain_block(odd.as_bytes(), 1), "{odd}");
        }
    }

    #[test]
    fn the_first_block_opens_the_root_with_its_namespaces_and_is_plain() {
        assert!(plain_block(
            br#"<worksheet xmlns="urn:main" xmlns:x="u"><sheetData><row r="1"/>"#,
            0
        ));
    }

    #[test]
    fn a_block_of_rows_without_a_prefix_or_a_declaration_is_plain() {
        assert!(plain_block(ROW.as_bytes(), 1));
    }

    #[test]
    fn tail_after_sheet_data_is_not_looked_at() {
        let tail = format!(
            r#"{ROW}</sheetData><extLst><ext xmlns:x14="urn:x"><x14:id>1</x14:id></ext></extLst></worksheet>"#
        );
        assert!(plain_block(tail.as_bytes(), 3));
    }

    #[test]
    fn a_foreign_element_before_the_end_of_sheet_data_is_not_plain() {
        let before = format!("{ROW}<mc:AlternateContent/></sheetData>");
        assert!(!plain_block(before.as_bytes(), 3));
    }

    #[test]
    fn a_block_that_holds_the_start_of_the_data_is_not_plain() {
        assert!(!plain_block(format!("<sheetData>{ROW}").as_bytes(), 1));
    }

    #[test]
    fn a_block_that_closes_the_data_and_opens_it_again_is_not_plain() {
        // Opened again in the same block that closes it.
        assert!(!plain_block(
            format!("{ROW}</sheetData><sheetData>{ROW}").as_bytes(),
            1
        ));
    }

    #[test]
    fn a_first_block_that_holds_the_start_of_the_data_is_plain() {
        assert!(plain_block(format!("<sheetData>{ROW}").as_bytes(), 0));
    }

    #[test]
    fn a_block_with_nested_or_unclosed_rows_is_not_plain() {
        for nested in [
            r#"<row r="2"><c r="A2"><v>1</v></c><row r="3"/></row>"#,
            r#"<row r="2"><row r="3"><c r="A3"/></row ></row >"#,
            r#"<row r="2"><c r="A2"/>"#,
        ] {
            assert!(!plain_block(nested.as_bytes(), 1), "{nested}");
        }
    }

    #[test]
    fn a_block_of_closed_rows_is_plain() {
        assert!(plain_block(
            br#"<row r="2"><c r="A2"/></row ><row r="3"/>"#,
            1
        ));
    }

    #[test]
    fn rows_without_their_place_are_not_addressed() {
        for odd in [
            "<row>",
            r#"<row spans="1:2">"#,
            r#"<row r="-1">"#,
            r#"<row r=" -1x" spans="1:1">"#,
            r"<row r='-1'>",
            r#"<row r="&#45;1">"#,
            r#"<row r="&#x2d;1">"#,
        ] {
            assert!(!rows_addressed(odd.as_bytes()), "{odd}");
        }
    }

    #[test]
    fn rows_with_their_place_or_without_a_row_are_addressed() {
        for fine in [
            r#"<row r="5">"#,
            r"<row r='5'>",
            r#"<row r="0">"#,
            r#"<row r="abc">"#,
            r#"<rowBreaks count="1">"#,
        ] {
            assert!(rows_addressed(fine.as_bytes()), "{fine}");
        }
    }
}
