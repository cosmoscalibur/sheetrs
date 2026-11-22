//! A worksheet reader that parses blocks of rows on several threads.
//!
//! One thread inflates the part and cuts it at row starts; workers parse the blocks into
//! partial sheets that are appended in order as they arrive, so that only the blocks being parsed
//! and those waiting for an earlier one are in memory besides the sheet. A row without its `r`
//! attribute would lose the count of the rows before it, so a part with such a row is left to the
//! sequential reader.

use std::collections::BTreeMap;
use std::io::Read;
use std::sync::Mutex;
use std::sync::mpsc::{channel, sync_channel};
use std::thread;

use sheetrs_core::{AbsorbError, Frame, SheetBuilder, Workbook};
use zip::result::ZipError;

use crate::Error;
use crate::worksheet::{ValueContext, parse_worksheet as parse_sequentially};

/// A block's index and what parsing it gave: its cells as a workbook, and the part around them.
type Block = (usize, Result<(Workbook, Frame), Error>);

/// Bytes of inflated XML a block holds, roughly.
const BLOCK_BYTES: usize = 1 << 20;

/// Why the blocks stopped being appended.
enum Stop {
    /// Two blocks held a cell at the same address.
    Overlap,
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
        let (partial, block) = outcome.map_err(Stop::Failed)?;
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
    let (job_sender, job_receiver) = sync_channel::<(usize, Vec<u8>)>(workers * 2);
    let job_receiver = Mutex::new(job_receiver);
    let job_receiver = &job_receiver;
    let (result_sender, result_receiver) = channel::<Block>();
    thread::scope(move |scope| {
        for _ in 0..workers {
            let result_sender = result_sender.clone();
            scope.spawn(move || {
                loop {
                    let job = job_receiver
                        .lock()
                        .ok()
                        .and_then(|receiver| receiver.recv().ok());
                    let Some((index, bytes)) = job else { break };
                    let mut partial = Workbook::new();
                    let mut builder = partial.sheet_builder("");
                    let outcome = parse_sequentially(
                        bytes.as_slice(),
                        &mut builder,
                        context,
                        part,
                        index == 0,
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
        let produced = produce_blocks(&mut source, |index, block| {
            // The blocks that are done are appended while the next ones are cut.
            while let Ok(arrived) = result_receiver.try_recv() {
                assembly.arrived(arrived);
            }
            if assembly.stopped.is_some() {
                return false;
            }
            if !rows_addressed(&block) {
                unaddressed = true;
                return false;
            }
            sent += 1;
            job_sender.send((index, block)).is_ok()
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
            Some(Stop::Overlap) => return Ok(None),
            Some(Stop::Failed(error)) => return Err(error),
            None => {}
        }
        debug_assert_eq!(assembly.next, sent);
        Ok(Some(assembly.frame))
    })
}

/// Whether every row that starts in `block` says which row it is.
fn rows_addressed(block: &[u8]) -> bool {
    let mut rest = block;
    while let Some(at) = rest.windows(4).position(|window| window == b"<row") {
        rest = &rest[at + 4..];
        match rest.first() {
            Some(b' ' | b'\t' | b'\n' | b'\r') => {
                let end = rest
                    .iter()
                    .position(|byte| *byte == b'>')
                    .unwrap_or(rest.len());
                let tag = &rest[..end];
                let named = |quote: u8| {
                    tag.windows(4).any(|window| {
                        window[0].is_ascii_whitespace()
                            && window[1] == b'r'
                            && window[2] == b'='
                            && window[3] == quote
                    })
                };
                if !named(b'"') && !named(b'\'') {
                    return false;
                }
            }
            // `<row>` has no attributes, and `<rowBreaks` is another element.
            Some(b'>' | b'/') => return false,
            _ => {}
        }
    }
    true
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
