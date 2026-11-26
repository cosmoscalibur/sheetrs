//! The graph as bytes, so that a workbook that was calculated once is calculated again after a
//! change without reading its formulas: the entries, the rectangles each reads, the index of the
//! cells, and the formulas that are due whatever changes.
//!
//! Every number is an unsigned LEB128. Entries are in the order of the workbook (sheet, column,
//! row), so a place is written as its distance from the one before.

use sheetrs_core::CellPos;
use sheetrs_formula::Resolved;

use super::{ArrayExtents, CellHolder, Entry, Graph, Holds};

const STALE: u8 = 1;
const FLAGGED: u8 = 2;
const VOLATILE: u8 = 4;
const EXTENT: u8 = 8;

fn put(out: &mut Vec<u8>, mut number: u64) {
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

fn put_usize(out: &mut Vec<u8>, number: usize) {
    put(out, u64::try_from(number).unwrap_or(u64::MAX));
}

fn put_area(out: &mut Vec<u8>, area: &Resolved) {
    put_usize(out, area.sheets.0);
    put_usize(out, area.sheets.1 - area.sheets.0);
    put(out, u64::from(area.rows.0));
    put(out, u64::from(area.rows.1 - area.rows.0));
    put(out, u64::from(area.columns.0));
    put(out, u64::from(area.columns.1 - area.columns.0));
}

/// The greatest row and column of a sheet: the rows fit the 20 bits of a key.
const LAST_ROW: u32 = (1 << 20) - 1;
const LAST_COLUMN: u32 = 16_383;

struct Reader<'a> {
    bytes: &'a [u8],
    at: usize,
    /// How many sheets the workbook has: no place or rectangle is in a sheet beyond them.
    sheets: usize,
}

impl Reader<'_> {
    fn byte(&mut self) -> Option<u8> {
        let byte = *self.bytes.get(self.at)?;
        self.at += 1;
        Some(byte)
    }

    fn number(&mut self) -> Option<u64> {
        let mut number = 0_u64;
        let mut shift = 0_u32;
        loop {
            let byte = self.byte()?;
            number |= u64::from(byte & 0x7f).checked_shl(shift)?;
            if byte & 0x80 == 0 {
                return Some(number);
            }
            shift += 7;
            if shift > 63 {
                return None;
            }
        }
    }

    fn small(&mut self) -> Option<u32> {
        u32::try_from(self.number()?).ok()
    }

    fn size(&mut self) -> Option<usize> {
        usize::try_from(self.number()?).ok()
    }

    /// A count that the rest of the bytes can hold, so that a cut file cannot ask for more memory
    /// than it is long.
    fn count(&mut self) -> Option<usize> {
        let count = self.size()?;
        (count <= self.bytes.len()).then_some(count)
    }

    fn area(&mut self) -> Option<Resolved> {
        let sheet = self.size()?;
        let sheets = (sheet, sheet.checked_add(self.size()?)?);
        let row = self.small()?;
        let rows = (row, row.checked_add(self.small()?)?);
        let column = self.small()?;
        let columns = (column, column.checked_add(self.small()?)?);
        (sheets.1 < self.sheets && rows.1 <= LAST_ROW && columns.1 <= LAST_COLUMN).then_some(
            Resolved {
                sheets,
                rows,
                columns,
            },
        )
    }
}

impl Graph {
    /// The graph as bytes. The formulas that are due whatever changes are those that the graph
    /// finds due now, so it is written from the graph of a workbook that was calculated.
    pub(crate) fn to_bytes(&self) -> Vec<u8> {
        let mut out = Vec::new();
        put_usize(&mut out, self.entries.len());
        let (mut sheet, mut col, mut row) = (0_usize, 0_u32, 0_u32);
        for (id, entry) in self.entries.iter().enumerate() {
            let same_sheet = entry.sheet() == sheet;
            let same_column = same_sheet && entry.pos.col == col;
            put_usize(&mut out, entry.sheet() - sheet);
            put(
                &mut out,
                u64::from(if same_sheet {
                    entry.pos.col - col
                } else {
                    entry.pos.col
                }),
            );
            put(
                &mut out,
                u64::from(if same_column {
                    entry.pos.row - row
                } else {
                    entry.pos.row
                }),
            );
            (sheet, col, row) = (entry.sheet(), entry.pos.col, entry.pos.row);
            let mut flags = 0;
            if entry.stale {
                flags |= STALE;
            }
            if entry.flagged {
                flags |= FLAGGED;
            }
            if entry.volatile {
                flags |= VOLATILE;
            }
            let extent = self.array_extent(id);
            if extent.is_some() {
                flags |= EXTENT;
            }
            out.push(flags);
            if let Some((first, last)) = extent {
                for number in [first.row, first.col, last.row, last.col] {
                    put(&mut out, u64::from(number));
                }
            }
            put_usize(&mut out, entry.precedents().len());
        }
        // The rectangles come once for each formula that reads them, in the order of the formulas.
        put_usize(&mut out, self.area_ids.len());
        for entry in &self.entries {
            for area in self.precedent_areas(entry) {
                put_area(&mut out, area);
            }
        }
        put_usize(&mut out, self.index.len());
        let mut before = 0_u64;
        for held in &self.index {
            put(&mut out, held.key() - before);
            before = held.key();
            put(&mut out, u64::from(held.id()));
        }
        for ids in [&self.unreadable, &self.hidden_rows, &self.filtered_rows] {
            put_usize(&mut out, ids.len());
            for id in ids {
                put_usize(&mut out, *id);
            }
        }
        put_usize(&mut out, self.places.len());
        for (id, area) in &self.places {
            put_usize(&mut out, *id);
            put_area(&mut out, area);
        }
        let due: Vec<usize> = self
            .due()
            .iter()
            .enumerate()
            .filter(|(_, due)| **due)
            .map(|(id, _)| id)
            .collect();
        put_usize(&mut out, due.len());
        for id in due {
            put_usize(&mut out, id);
        }
        out
    }

    /// The graph that `bytes` hold for a workbook of `sheets` sheets, or `None` when they are not one.
    pub(crate) fn from_bytes(bytes: &[u8], sheets: usize) -> Option<Self> {
        let mut reader = Reader {
            bytes,
            at: 0,
            sheets,
        };
        let (entries, array_extents, area_count) = read_entries(&mut reader)?;
        let count = entries.len();
        let mut areas: Vec<Resolved> = Vec::new();
        let mut area_ids = Vec::with_capacity(area_count);
        let mut interner = super::Interner::default();
        for _ in 0..area_count {
            let area = reader.area()?;
            let place = super::intern(&mut areas, &mut interner, area)?;
            area_ids.push(place);
        }
        let index_count = reader.count()?;
        let mut index = Vec::with_capacity(index_count);
        let mut key = 0_u64;
        for _ in 0..index_count {
            key = key.checked_add(reader.number()?)?;
            let id = reader.small()?;
            if usize::try_from(id).ok()? >= count {
                return None;
            }
            index.push(CellHolder::new(key, id));
        }
        let mut lists: [Vec<usize>; 3] = [Vec::new(), Vec::new(), Vec::new()];
        for list in &mut lists {
            for _ in 0..reader.count()? {
                let id = reader.size()?;
                if id >= count {
                    return None;
                }
                list.push(id);
            }
        }
        let [unreadable, hidden_rows, filtered_rows] = lists;
        let mut places = Vec::new();
        for _ in 0..reader.count()? {
            let id = reader.size()?;
            if id >= count {
                return None;
            }
            places.push((id, reader.area()?));
        }
        let mut base = Vec::new();
        for _ in 0..reader.count()? {
            let id = reader.small()?;
            if usize::try_from(id).ok()? >= count {
                return None;
            }
            base.push(id);
        }
        if reader.at != bytes.len() {
            return None;
        }
        Some(Self {
            unread: unreadable.len(),
            entries,
            array_extents,
            areas,
            area_ids,
            index,
            unreadable,
            hidden_rows,
            filtered_rows,
            places,
            base: Some(base),
            reverse: std::sync::OnceLock::new(),
        })
    }
}

/// The formulas of a graph, and how many rectangles they read in all.
fn read_entries(reader: &mut Reader<'_>) -> Option<(Vec<Entry>, ArrayExtents, usize)> {
    let count = reader.count()?;
    let mut entries: Vec<Entry> = Vec::with_capacity(count);
    let mut array_extents = Vec::new();
    let (mut sheet, mut col, mut row) = (0_usize, 0_u32, 0_u32);
    let mut start = 0_u32;
    for _ in 0..count {
        sheet = sheet.checked_add(reader.size()?)?;
        let same_sheet = entries.last().is_some_and(|entry| entry.sheet() == sheet);
        col = if same_sheet {
            col.checked_add(reader.small()?)?
        } else {
            reader.small()?
        };
        let same_column = same_sheet && entries.last().is_some_and(|entry| entry.pos.col == col);
        row = if same_column {
            row.checked_add(reader.small()?)?
        } else {
            reader.small()?
        };
        if sheet >= reader.sheets || col > LAST_COLUMN || row > LAST_ROW {
            return None;
        }
        let flags = reader.byte()?;
        let extent = if flags & EXTENT == 0 {
            None
        } else {
            let first = CellPos {
                row: reader.small()?,
                col: reader.small()?,
            };
            let last = CellPos {
                row: reader.small()?,
                col: reader.small()?,
            };
            if last.row < first.row
                || last.col < first.col
                || last.row > LAST_ROW
                || last.col > LAST_COLUMN
            {
                return None;
            }
            Some((first, last))
        };
        let end = start.checked_add(reader.small()?)?;
        entries.push(Entry {
            sheet: u32::try_from(sheet).ok()?,
            pos: CellPos { row, col },
            precedents: (start, end),
            stale: flags & STALE != 0,
            flagged: flags & FLAGGED != 0,
            volatile: flags & VOLATILE != 0,
            holds: Holds::Formula,
        });
        if let Some(extent) = extent {
            array_extents.push((u32::try_from(entries.len() - 1).ok()?, extent));
        }
        start = end;
    }
    let area_count = reader.count()?;
    (usize::try_from(start).ok()? == area_count).then_some((entries, array_extents, area_count))
}
