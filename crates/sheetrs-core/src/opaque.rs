//! What a workbook carries without interpreting it, so that a writer of the same format can
//! put it back.

use std::cmp::Reverse;
use std::collections::{BTreeMap, BinaryHeap, HashMap};

use crate::coord::{CellPos, MAX_COLS, MAX_ROWS};
use crate::lines::{LineAttrs, LineTable, LineVisibility, Size};
use crate::workbook::DateSystem;

/// A file format whose package a workbook can carry.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum PackageFormat {
    /// An XLSX package.
    Xlsx,
    /// An ODS package.
    Ods,
}

/// An entry of a package that the model does not interpret.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct OpaquePart {
    /// The path of the entry in the package.
    pub name: String,
    /// The bytes of the entry, as they were read.
    pub bytes: Vec<u8>,
}

/// The bytes of an XML part before and after the element that the model replaces.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct Frame {
    /// Everything up to the start of the replaced element.
    pub head: Vec<u8>,
    /// Everything after the end of the replaced element.
    pub tail: Vec<u8>,
    /// Whether the name of the replaced element has a namespace prefix, which a writer that
    /// builds the element cannot reproduce.
    pub prefixed: bool,
}

/// The part of a package that holds the cells, as it was read, with what the model held of it.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Pristine {
    /// The part, compressed as the package had it, alone in a ZIP archive.
    pub entry: Vec<u8>,
    /// What [`crate::Workbook::fingerprint`] was when the part was read. A writer that finds
    /// the same fingerprint writes the part as it was.
    pub fingerprint: u64,
}

/// The package a workbook was read from, apart from what the model holds.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct OpaquePackage {
    /// The format of the package.
    pub format: PackageFormat,
    /// The entries the writer copies as they are.
    pub parts: Vec<OpaquePart>,
    /// The main part of the workbook around its list of sheets.
    pub frame: Frame,
    /// How the package counted dates, which `frame` repeats.
    pub date_system: DateSystem,
    /// The part with the cells, when the writer can put it back as it was while the workbook is
    /// as it was read.
    pub pristine: Option<Pristine>,
    /// Where the shared strings are; text is written inline when the package had none.
    pub shared_strings: Option<String>,
    /// The paths of the parts of the sheets the package had when it was read, whether the
    /// workbook still has those sheets or not.
    pub sheet_parts: Vec<String>,
}

/// What a sheet carries from its package, apart from its cells.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct SheetOpaque {
    /// The part of the sheet around its cells.
    pub frame: Frame,
    /// The path of the part of the sheet in the package.
    pub part: String,
    /// The attributes of the entry of the sheet in the workbook part, except its name and state.
    pub entry: String,
}

/// The mark of a style id of a cell that the result of its formula gave: it goes where the cell
/// goes, and a style given to the cell takes its place.
const DEDUCED: u32 = 1 << 31;

/// Rows or cells that share an id, as runs of consecutive rows.
#[derive(Debug, Clone, Default)]
pub(crate) struct Runs {
    /// First row to (last row, id).
    runs: BTreeMap<u32, (u32, u32)>,
}

impl Runs {
    /// Gives rows `first..=last` the id `id`; rows that already have one keep it.
    pub(crate) fn set(&mut self, first: u32, last: u32, id: u32) {
        if first > last {
            return;
        }
        let before = self
            .runs
            .range(..=first)
            .next_back()
            .map(|(start, (end, found))| (*start, *end, *found));
        if let Some((_, end, _)) = before.filter(|(_, end, _)| *end >= first) {
            if end < last {
                self.set(end + 1, last, id);
            }
            return;
        }
        let after = self
            .runs
            .range(first..)
            .next()
            .map(|(start, (end, _))| (*start, *end))
            .filter(|(start, _)| *start <= last);
        if let Some((start, end)) = after {
            self.set(first, start - 1, id);
            if end < last {
                self.set(end + 1, last, id);
            }
            return;
        }
        let start = match before {
            Some((start, end, found)) if end + 1 == first && found == id => start,
            _ => first,
        };
        let mut end = last;
        if let Some((next_end, next_id)) = last
            .checked_add(1)
            .and_then(|next| self.runs.get(&next).copied())
            && next_id == id
        {
            self.runs.remove(&(last + 1));
            end = next_end;
        }
        self.runs.insert(start, (end, id));
    }

    /// Removes the id of the rows `first..=last`.
    pub(crate) fn clear(&mut self, first: u32, last: u32) {
        let touched: Vec<(u32, u32, u32)> = self.overlapping(first, last).collect();
        for (low, high, id) in touched {
            self.runs.remove(&low);
            if low < first {
                self.runs.insert(low, (first - 1, id));
            }
            if high > last {
                self.runs.insert(last + 1, (high, id));
            }
        }
    }

    pub(crate) fn iter(&self) -> impl Iterator<Item = (u32, u32, u32)> + '_ {
        self.runs
            .iter()
            .map(|(first, (last, id))| (*first, *last, *id))
    }

    /// The runs that have a row in `first..=last`, in order.
    pub(crate) fn overlapping(
        &self,
        first: u32,
        last: u32,
    ) -> impl Iterator<Item = (u32, u32, u32)> + '_ {
        let straddling = self
            .runs
            .range(..first)
            .next_back()
            .filter(|(_, (end, _))| *end >= first);
        straddling
            .into_iter()
            .chain(self.runs.range(first..=last))
            .map(|(start, (end, id))| (*start, *end, *id))
    }

    /// Removes the rows `first..first + count` and moves the rows after them up; the runs that
    /// the removal brings together and that have the same id become one.
    pub(crate) fn delete(&mut self, first: u32, count: u32) {
        let end = first + count;
        let mut kept: BTreeMap<u32, (u32, u32)> = BTreeMap::new();
        let mut put = |low: u32, high: u32, id: u32| {
            let before = kept
                .iter()
                .next_back()
                .map(|(start, (last, found))| (*start, *last, *found));
            match before {
                Some((start, last, found)) if last + 1 == low && found == id => {
                    kept.insert(start, (high, id));
                }
                _ => {
                    kept.insert(low, (high, id));
                }
            }
        };
        for (low, (high, id)) in std::mem::take(&mut self.runs) {
            if high < first {
                put(low, high, id);
            } else if low >= end {
                put(low - count, high - count, id);
            } else {
                if low < first {
                    put(low, first - 1, id);
                }
                if high >= end {
                    put(first, high - count, id);
                }
            }
        }
        self.runs = kept;
    }

    /// The id of the row `row`.
    pub(crate) fn get(&self, row: u32) -> Option<u32> {
        self.runs
            .range(..=row)
            .next_back()
            .filter(|(_, (high, _))| *high >= row)
            .map(|(_, (_, id))| *id)
    }

    /// Opens a gap of `count` rows before the row `first`: the rows from it move down, and a run
    /// that spans it is cut in two. What moves past the last row, `limit - 1`, is dropped.
    pub(crate) fn insert(&mut self, first: u32, count: u32, limit: u32) {
        let last = limit - 1;
        let mut moved: BTreeMap<u32, (u32, u32)> = BTreeMap::new();
        let mut put = |low: u32, high: u32, id: u32| {
            if low <= last {
                moved.insert(low, (high.min(last), id));
            }
        };
        for (low, (high, id)) in std::mem::take(&mut self.runs) {
            if high < first {
                put(low, high, id);
            } else if low >= first {
                put(low + count, high + count, id);
            } else {
                put(low, first - 1, id);
                put(first + count, high + count, id);
            }
        }
        self.runs = moved;
    }

    pub(crate) fn is_empty(&self) -> bool {
        self.runs.is_empty()
    }
}

/// Cells of one column, from `first` to `last` (from zero), that have the style `style` in their
/// package.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct StyleRun {
    /// The column.
    pub col: u32,
    /// The first row.
    pub first: u32,
    /// The last row.
    pub last: u32,
    /// The style, as the package numbers it.
    pub style: u32,
}

/// The opaque state of the rows and cells of a sheet.
#[derive(Debug, Clone, Default)]
pub(crate) struct Appearance {
    pub(crate) opaque: Option<SheetOpaque>,
    /// The attributes of the rows, by run.
    pub(crate) rows: Runs,
    /// The attributes of the columns, by run.
    pub(crate) cols: Runs,
    /// The width of the columns that have none of their own.
    pub(crate) default_column_width: Option<Size>,
    lines: LineTable,
    /// The style id of the cells, by column.
    pub(crate) styles: BTreeMap<u32, Runs>,
    /// Whether some cell ever took the style of the result of its formula, which spares looking
    /// for it in every cell that is written.
    deduces: bool,
    /// The cells whose text has formatting, with the formatted text and the text it has
    /// without formatting.
    pub(crate) rich: HashMap<CellPos, usize>,
    pub(crate) rich_texts: Vec<(String, String)>,
    rich_ids: HashMap<(String, String), usize>,
}

impl Appearance {
    /// Gives the row the attributes `attrs` unless it has some.
    pub(crate) fn set_row(&mut self, row: u32, attrs: &LineAttrs) {
        self.set_rows(row, row, attrs);
    }

    /// Gives the rows `first..=last` the attributes `attrs` unless they have some.
    pub(crate) fn set_rows(&mut self, first: u32, last: u32, attrs: &LineAttrs) {
        let id = self.lines.id(attrs);
        self.rows.set(first, last, id);
    }

    /// Gives the rows `first..=last` the attributes `attrs`, whatever they had.
    pub(crate) fn replace_rows(&mut self, first: u32, last: u32, attrs: &LineAttrs) {
        self.rows.clear(first, last);
        if !attrs.is_default() {
            self.set_rows(first, last, attrs);
        }
    }

    /// Gives the columns `first..=last` the attributes `attrs` unless they have some.
    pub(crate) fn set_columns(&mut self, first: u32, last: u32, attrs: &LineAttrs) {
        let id = self.lines.id(attrs);
        self.cols.set(first, last, id);
    }

    /// Gives the columns `first..=last` the attributes `attrs`, whatever they had.
    pub(crate) fn replace_columns(&mut self, first: u32, last: u32, attrs: &LineAttrs) {
        self.cols.clear(first, last);
        if !attrs.is_default() {
            self.set_columns(first, last, attrs);
        }
    }

    /// Makes filtered the hidden rows that an automatic filter over the rows `first..=last`
    /// hides: a stretch of consecutive hidden rows that starts inside the range, up to its end.
    /// A stretch that starts before the range stays hidden by hand, all of it.
    pub(crate) fn filter_hidden_rows(&mut self, first: u32, last: u32) {
        let hidden: Vec<(u32, u32)> = self
            .runs(&self.rows)
            .filter(|(_, _, attrs)| attrs.visibility == LineVisibility::Hidden)
            .map(|(low, high, _)| (low, high))
            .collect();
        let mut stretch_start = 0;
        let mut previous_end: Option<u32> = None;
        let mut targets = Vec::new();
        for (low, high) in hidden {
            if previous_end.is_none_or(|end| end.checked_add(1) != Some(low)) {
                stretch_start = low;
            }
            previous_end = Some(high);
            if (first..=last).contains(&stretch_start) && low <= last {
                targets.push((low, high.min(last)));
            }
        }
        for (low, high) in targets {
            if let Some(attrs) = self.row_attrs(low).cloned() {
                self.replace_rows(
                    low,
                    high,
                    &LineAttrs {
                        visibility: LineVisibility::Filtered,
                        ..attrs
                    },
                );
            }
        }
    }

    pub(crate) fn row_attrs(&self, row: u32) -> Option<&LineAttrs> {
        self.rows.get(row).map(|id| self.lines.get(id))
    }

    pub(crate) fn column_attrs(&self, col: u32) -> Option<&LineAttrs> {
        self.cols.get(col).map(|id| self.lines.get(id))
    }

    /// The runs of `lines` with their attributes.
    pub(crate) fn runs<'a>(
        &'a self,
        lines: &'a Runs,
    ) -> impl Iterator<Item = (u32, u32, &'a LineAttrs)> + 'a {
        lines
            .iter()
            .map(|(first, last, id)| (first, last, self.lines.get(id)))
    }

    /// The runs of `lines` that have a row in `first..=last`, with their attributes.
    pub(crate) fn runs_between<'a>(
        &'a self,
        lines: &'a Runs,
        first: u32,
        last: u32,
    ) -> impl Iterator<Item = (u32, u32, &'a LineAttrs)> + 'a {
        lines
            .overlapping(first, last)
            .map(|(start, end, id)| (start, end, self.lines.get(id)))
    }

    pub(crate) fn set_rich(&mut self, pos: CellPos, plain: &str, formatted: &str) {
        let key = (plain.to_owned(), formatted.to_owned());
        let known = self.rich_ids.get(&key).copied();
        let id = known.unwrap_or_else(|| {
            let id = self.rich_texts.len();
            self.rich_ids.insert(key.clone(), id);
            self.rich_texts.push(key);
            id
        });
        self.rich.insert(pos, id);
    }

    /// Removes the rows `first..first + count` and moves the ones after them up.
    pub(crate) fn delete_rows(&mut self, first: u32, count: u32) {
        self.rows.delete(first, count);
        for runs in self.styles.values_mut() {
            runs.delete(first, count);
        }
        let end = first + count;
        self.rich = std::mem::take(&mut self.rich)
            .into_iter()
            .filter(|(pos, _)| pos.row < first || pos.row >= end)
            .map(|(pos, id)| {
                let row = if pos.row >= end {
                    pos.row - count
                } else {
                    pos.row
                };
                (CellPos { row, ..pos }, id)
            })
            .collect();
    }

    /// Opens `count` rows before the row `first`: the rows from it move down, and the new rows
    /// take the attributes and the cell styles of the row above, but whether the row that they
    /// displace is shown, hidden by hand or filtered. Those before the first row have the cell
    /// style `default` in the columns with a style, as the office gives them.
    pub(crate) fn insert_rows(&mut self, first: u32, count: u32, default: u32) {
        let above = first.checked_sub(1);
        let mut attrs = above
            .and_then(|row| self.row_attrs(row))
            .cloned()
            .unwrap_or_default();
        attrs.visibility = self
            .row_attrs(first)
            .map_or(LineVisibility::Shown, |displaced| displaced.visibility);
        self.rows.insert(first, count, MAX_ROWS);
        for runs in self.styles.values_mut() {
            let style = above.and_then(|row| runs.get(row));
            runs.insert(first, count, MAX_ROWS);
            if let Some(style) = style {
                runs.set(first, first + count - 1, style);
            }
        }
        if above.is_none() {
            let styled: Vec<u32> = self.styled_columns().collect();
            for col in styled {
                let runs = self.styles.entry(col).or_default();
                runs.set(first, first + count - 1, default);
            }
        }
        self.rich = std::mem::take(&mut self.rich)
            .into_iter()
            .map(|(pos, id)| {
                let row = if pos.row >= first {
                    pos.row + count
                } else {
                    pos.row
                };
                (CellPos { row, ..pos }, id)
            })
            .collect();
        if !attrs.is_default() {
            let id = self.lines.id(&attrs);
            self.rows.set(first, first + count - 1, id);
        }
    }

    /// The columns that have a cell style of their own.
    pub(crate) fn styled_columns(&self) -> impl Iterator<Item = u32> + '_ {
        self.runs(&self.cols)
            .filter(|(.., attrs)| attrs.style.is_some())
            .flat_map(|(from, to, _)| from..=to)
    }

    /// Opens `count` columns before the column `first`: the columns from it move right, the new
    /// columns take the cell styles and the column style of the column on their left and the
    /// other attributes of the column at `first`, and each the width of the column that was at
    /// its place (the second new column the width of the column after `first`, and so on).
    pub(crate) fn insert_columns(&mut self, first: u32, count: u32) {
        let last = (first + count - 1).min(MAX_COLS - 1);
        let displaced = self.column_attrs(first).cloned().unwrap_or_default();
        let left_style = first
            .checked_sub(1)
            .and_then(|col| self.column_attrs(col))
            .and_then(|attrs| attrs.style);
        let sizes: Vec<(Option<Size>, bool)> = (first..=last)
            .map(|col| {
                self.column_attrs(col)
                    .map_or((None, false), |attrs| (attrs.size, attrs.custom))
            })
            .collect();
        self.cols.insert(first, count, MAX_COLS);
        for (col, (size, custom)) in (first..=last).zip(sizes) {
            let attrs = LineAttrs {
                size,
                custom,
                style: left_style,
                ..displaced.clone()
            };
            if !attrs.is_default() {
                let id = self.lines.id(&attrs);
                self.cols.set(col, col, id);
            }
        }
        let left = first
            .checked_sub(1)
            .and_then(|col| self.styles.get(&col))
            .cloned();
        self.styles = std::mem::take(&mut self.styles)
            .into_iter()
            .map(|(col, runs)| (if col >= first { col + count } else { col }, runs))
            .filter(|(col, _)| *col < MAX_COLS)
            .collect();
        if let Some(runs) = left {
            for col in first..(first + count).min(MAX_COLS) {
                self.styles.insert(col, runs.clone());
            }
        }
        self.rich = std::mem::take(&mut self.rich)
            .into_iter()
            .map(|(pos, id)| {
                let col = if pos.col >= first {
                    pos.col + count
                } else {
                    pos.col
                };
                (CellPos { col, ..pos }, id)
            })
            .collect();
    }

    /// Removes the columns `first..first + count` and moves the ones after them left.
    pub(crate) fn delete_columns(&mut self, first: u32, count: u32) {
        self.cols.delete(first, count);
        let end = first + count;
        self.styles = std::mem::take(&mut self.styles)
            .into_iter()
            .filter(|(col, _)| *col < first || *col >= end)
            .map(|(col, runs)| (if col >= end { col - count } else { col }, runs))
            .collect();
        self.rich = std::mem::take(&mut self.rich)
            .into_iter()
            .filter(|(pos, _)| pos.col < first || pos.col >= end)
            .map(|(pos, id)| {
                let col = if pos.col >= end {
                    pos.col - count
                } else {
                    pos.col
                };
                (CellPos { col, ..pos }, id)
            })
            .collect();
    }

    /// The runs of the styles that the cells inside the rectangle from `first` to `last` show:
    /// their own, else that of their row, else that of their column. `own` takes the styles of
    /// the cells into account; without it, only the cells that a row or a column styles are given.
    pub(crate) fn shown_styles_in(
        &self,
        first: CellPos,
        last: CellPos,
        own: bool,
    ) -> Vec<StyleRun> {
        let rows: Vec<(u32, u32, u32)> = self
            .runs_between(&self.rows, first.row, last.row)
            .filter_map(|(low, high, attrs)| {
                Some((low.max(first.row), high.min(last.row), attrs.style?))
            })
            .collect();
        let mut found = Vec::new();
        for col in first.col..=last.col {
            let mut shown = Runs::default();
            if let Some(style) = self.column_attrs(col).and_then(|attrs| attrs.style) {
                shown.set(first.row, last.row, style);
            }
            for &(low, high, style) in &rows {
                shown.clear(low, high);
                shown.set(low, high, style);
            }
            if let Some(cells) = self.styles.get(&col).filter(|_| own) {
                for (low, high, style) in cells.iter() {
                    if high >= first.row && low <= last.row {
                        let (low, high) = (low.max(first.row), high.min(last.row));
                        shown.clear(low, high);
                        shown.set(low, high, style & !DEDUCED);
                    }
                }
            }
            found.extend(shown.iter().map(|(low, high, style)| StyleRun {
                col,
                first: low,
                last: high,
                style,
            }));
        }
        found
    }

    /// Gives the cells inside the rectangle from `first` to `last` that have no style of their own
    /// and whose row or column has one the style `style`.
    pub(crate) fn cover_line_styles(&mut self, first: CellPos, last: CellPos, style: u32) {
        for line in self.shown_styles_in(first, last, false) {
            let runs = self.styles.entry(line.col).or_default();
            let mut gaps = Vec::new();
            let mut next = line.first;
            for (low, high, _) in runs.overlapping(line.first, line.last) {
                if low > next {
                    gaps.push((next, low - 1));
                }
                next = next.max(high.saturating_add(1));
            }
            if next <= line.last {
                gaps.push((next, line.last));
            }
            for (low, high) in gaps {
                runs.set(low, high, style);
            }
        }
    }

    /// The runs of styled cells inside the rectangle from `first` to `last`, cut to it.
    pub(crate) fn styles_in(&self, first: CellPos, last: CellPos) -> Vec<StyleRun> {
        let mut found = Vec::new();
        for (col, runs) in self.styles.range(first.col..=last.col) {
            for (low, high, style) in runs.iter() {
                if high >= first.row && low <= last.row {
                    found.push(StyleRun {
                        col: *col,
                        first: low.max(first.row),
                        last: high.min(last.row),
                        style: style & !DEDUCED,
                    });
                }
            }
        }
        found
    }

    /// The cells with formatted text inside the rectangle, with the plain and the formatted text.
    pub(crate) fn rich_in(&self, first: CellPos, last: CellPos) -> Vec<(CellPos, &str, &str)> {
        let mut found: Vec<(CellPos, &str, &str)> = self
            .rich
            .iter()
            .filter(|(pos, _)| {
                (first.row..=last.row).contains(&pos.row)
                    && (first.col..=last.col).contains(&pos.col)
            })
            .map(|(pos, id)| {
                let (plain, formatted) = &self.rich_texts[*id];
                (*pos, plain.as_str(), formatted.as_str())
            })
            .collect();
        found.sort_by_key(|(pos, _, _)| (pos.col, pos.row));
        found
    }

    /// Takes the styles and the formatted texts off the cells inside the rectangle.
    pub(crate) fn clear_region(&mut self, first: CellPos, last: CellPos) {
        for (_, runs) in self.styles.range_mut(first.col..=last.col) {
            runs.clear(first.row, last.row);
        }
        self.rich.retain(|pos, _| {
            !((first.row..=last.row).contains(&pos.row)
                && (first.col..=last.col).contains(&pos.col))
        });
    }

    /// Gives the cells of the run the style of the run, whatever they had.
    pub(crate) fn set_style_run(&mut self, run: &StyleRun) {
        let runs = self.styles.entry(run.col).or_default();
        runs.clear(run.first, run.last);
        runs.set(run.first, run.last, run.style);
    }

    /// The style of the cell at `pos` itself, apart from that of its row and column.
    pub(crate) fn cell_style(&self, pos: CellPos) -> Option<u32> {
        self.marked_style(pos).map(|style| style & !DEDUCED)
    }

    fn marked_style(&self, pos: CellPos) -> Option<u32> {
        self.styles.get(&pos.col)?.get(pos.row)
    }

    /// Whether the style of the cell at `pos` is one that the result of its formula gave it.
    pub(crate) fn is_deduced(&self, pos: CellPos) -> bool {
        self.marked_style(pos)
            .is_some_and(|style| style & DEDUCED != 0)
    }

    /// Gives the cell at `pos` the style `style` as the one of the result of its formula.
    pub(crate) fn set_deduced_style(&mut self, pos: CellPos, style: u32) {
        self.deduces = true;
        self.replace_style(pos, style | DEDUCED);
    }

    /// Leaves the style of the cell at `pos` as its own.
    pub(crate) fn keep_style(&mut self, pos: CellPos) {
        if self.deduces
            && self.is_deduced(pos)
            && let Some(style) = self.cell_style(pos)
        {
            self.replace_style(pos, style);
        }
    }

    /// The style that the row of `pos` gives its cells, else that of its column.
    pub(crate) fn line_style(&self, pos: CellPos) -> Option<u32> {
        self.row_attrs(pos.row)
            .and_then(|attrs| attrs.style)
            .or_else(|| self.column_attrs(pos.col).and_then(|attrs| attrs.style))
    }

    /// Gives the cell at `pos` the style `style` in place of the one it has.
    pub(crate) fn replace_style(&mut self, pos: CellPos, style: u32) {
        self.styles
            .entry(pos.col)
            .or_default()
            .clear(pos.row, pos.row);
        self.set_style(pos, style);
    }

    pub(crate) fn set_style(&mut self, pos: CellPos, style: u32) {
        self.styles
            .entry(pos.col)
            .or_default()
            .set(pos.row, pos.row, style);
    }

    /// Brings in the rows and cell styles of `other`, whose rows and cells this sheet does not
    /// hold.
    pub(crate) fn absorb(&mut self, other: &Appearance) {
        for (first, last, attrs) in other.runs(&other.rows) {
            let id = self.lines.id(attrs);
            self.rows.set(first, last, id);
        }
        for (first, last, attrs) in other.runs(&other.cols) {
            let id = self.lines.id(attrs);
            self.cols.set(first, last, id);
        }
        for (pos, id) in &other.rich {
            let (plain, formatted) = &other.rich_texts[*id];
            self.set_rich(*pos, plain, formatted);
        }
        for (col, runs) in &other.styles {
            let mine = self.styles.entry(*col).or_default();
            for (first, last, id) in runs.iter() {
                mine.set(first, last, id);
            }
        }
    }

    /// The rows and columns the styled cells span: first row, last row, first column, last
    /// column.
    pub(crate) fn styled_extent(&self) -> Option<(u32, u32, u32, u32)> {
        let mut extent: Option<(u32, u32, u32, u32)> = None;
        for (col, runs) in &self.styles {
            let first = runs.iter().next().map(|(first, _, _)| first);
            let last = runs.iter().last().map(|(_, last, _)| last);
            if let (Some(first), Some(last)) = (first, last) {
                extent = Some(match extent {
                    None => (first, last, *col, *col),
                    Some((a, b, c, d)) => (a.min(first), b.max(last), c.min(*col), d.max(*col)),
                });
            }
        }
        extent
    }

    pub(crate) fn styled_cells(&self) -> StyledCells {
        let columns: Vec<ColumnRuns> = self
            .styles
            .iter()
            .filter(|(_, runs)| !runs.is_empty())
            .map(|(col, runs)| (*col, runs.iter().collect()))
            .collect();
        let mut heap = BinaryHeap::new();
        for (index, (_, runs)) in columns.iter().enumerate() {
            if let Some((first, _, _)) = runs.first() {
                heap.push(Reverse((*first, index)));
            }
        }
        StyledCells {
            cursors: vec![0; columns.len()],
            columns,
            heap,
        }
    }
}

/// A column and its runs of rows, each as first row, last row and id.
type ColumnRuns = (u32, Vec<(u32, u32, u32)>);

/// The cells that have a style, row by row, with the style of each.
#[derive(Debug)]
pub struct StyledCells {
    /// Each column with its runs of rows.
    columns: Vec<ColumnRuns>,
    /// For each column, the run it is in.
    cursors: Vec<usize>,
    heap: BinaryHeap<Reverse<(u32, usize)>>,
}

impl Iterator for StyledCells {
    type Item = (CellPos, u32);

    fn next(&mut self) -> Option<Self::Item> {
        let Reverse((row, index)) = self.heap.pop()?;
        let (col, runs) = &self.columns[index];
        let run = &mut self.cursors[index];
        let (_, last, id) = runs[*run];
        if row < last {
            self.heap.push(Reverse((row + 1, index)));
        } else {
            *run += 1;
            if let Some((first, _, _)) = runs.get(*run) {
                self.heap.push(Reverse((*first, index)));
            }
        }
        Some((CellPos { row, col: *col }, id & !DEDUCED))
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn runs_extend_keep_first_id() {
        let mut runs = Runs::default();
        runs.set(0, 0, 1);
        runs.set(1, 1, 1);
        runs.set(2, 2, 2);
        runs.set(1, 4, 3);
        assert_eq!(
            runs.iter().collect::<Vec<_>>(),
            vec![(0, 1, 1), (2, 2, 2), (3, 4, 3)]
        );
    }

    #[test]
    fn runs_fill_gap_before_later_run() {
        let mut runs = Runs::default();
        runs.set(5, 6, 7);
        runs.set(2, 9, 8);
        assert_eq!(
            runs.iter().collect::<Vec<_>>(),
            vec![(2, 4, 8), (5, 6, 7), (7, 9, 8)]
        );
    }

    #[test]
    fn styled_cells_come_in_row_major_order() {
        let mut appearance = Appearance::default();
        for (row, col, style) in [(0, 1, 5), (1, 1, 5), (0, 0, 2), (1, 0, 3), (3, 0, 3)] {
            appearance.set_style(CellPos { row, col }, style);
        }
        let found: Vec<_> = appearance
            .styled_cells()
            .map(|(pos, style)| (pos.row, pos.col, style))
            .collect();
        assert_eq!(
            found,
            vec![(0, 0, 2), (0, 1, 5), (1, 0, 3), (1, 1, 5), (3, 0, 3)]
        );
    }

    /// Runs of the values 1 over 0..=1 and 2 over 2..=5 with a gap of two places inserted at 3.
    fn runs_with_a_gap() -> Runs {
        let mut runs = Runs::default();
        runs.set(0, 1, 1);
        runs.set(2, 5, 2);
        runs.insert(3, 2, 100);
        runs
    }

    #[test]
    fn gap_cuts_spanning_run() {
        assert_eq!(
            runs_with_a_gap().iter().collect::<Vec<_>>(),
            vec![(0, 1, 1), (2, 2, 2), (5, 7, 2)]
        );
    }

    #[test]
    fn a_gap_cutting_a_run_holds_no_value() {
        assert_eq!(runs_with_a_gap().get(3), None);
    }

    #[test]
    fn a_run_cut_by_a_gap_keeps_its_value_after_it() {
        assert_eq!(runs_with_a_gap().get(6), Some(2));
    }

    fn tall(visibility: LineVisibility) -> LineAttrs {
        LineAttrs {
            visibility,
            size: Some(Size::Points(30.0)),
            custom: true,
            style: None,
            extra: String::new(),
        }
    }

    fn hidden() -> LineAttrs {
        LineAttrs {
            visibility: LineVisibility::Hidden,
            ..LineAttrs::default()
        }
    }

    fn filtered() -> LineAttrs {
        LineAttrs {
            visibility: LineVisibility::Filtered,
            ..LineAttrs::default()
        }
    }

    #[test]
    fn inserted_rows_take_the_style_of_the_row_above() {
        let mut appearance = Appearance::default();
        appearance.set_style(CellPos { row: 0, col: 0 }, 7);
        appearance.set_style(CellPos { row: 1, col: 0 }, 8);
        appearance.insert_rows(1, 2, 0);
        let styles: Vec<_> = appearance
            .styled_cells()
            .map(|(pos, id)| (pos.row, id))
            .collect();
        assert_eq!(styles, vec![(0, 7), (1, 7), (2, 7), (3, 8)]);
    }

    #[test]
    fn inserted_rows_take_the_attributes_of_the_row_above_and_the_visibility_of_the_row_below() {
        let mut appearance = Appearance::default();
        appearance.set_row(0, &tall(LineVisibility::Hidden));
        appearance.set_row(1, &hidden());
        appearance.insert_rows(1, 2, 0);
        let rows: Vec<_> = appearance
            .runs(&appearance.rows)
            .map(|(first, last, attrs)| (first, last, attrs.clone()))
            .collect();
        assert_eq!(
            rows,
            vec![(0, 2, tall(LineVisibility::Hidden)), (3, 3, hidden())]
        );
    }

    #[test]
    fn inserted_rows_take_displaced_visibility() {
        let mut appearance = Appearance::default();
        appearance.set_rows(0, 1, &filtered());
        appearance.set_row(2, &hidden());
        appearance.insert_rows(1, 1, 0);
        appearance.insert_rows(4, 1, 0);
        appearance.insert_rows(6, 1, 0);
        let rows: Vec<_> = appearance
            .runs(&appearance.rows)
            .map(|(first, last, attrs)| (first, last, attrs.visibility))
            .collect();
        assert_eq!(
            rows,
            vec![
                (0, 2, LineVisibility::Filtered),
                (3, 3, LineVisibility::Hidden),
            ]
        );
    }

    fn rows_of(appearance: &Appearance) -> Vec<(u32, u32, LineVisibility)> {
        appearance
            .runs(&appearance.rows)
            .map(|(first, last, attrs)| (first, last, attrs.visibility))
            .collect()
    }

    #[test]
    fn inner_hidden_stretch_filtered() {
        let taller = LineAttrs {
            size: Some(Size::Points(30.0)),
            ..hidden()
        };
        let mut appearance = Appearance::default();
        appearance.set_rows(1, 2, &hidden());
        appearance.set_rows(3, 5, &taller);
        appearance.set_rows(8, 9, &hidden());
        appearance.set_row(11, &filtered());
        appearance.filter_hidden_rows(1, 8);
        assert_eq!(
            rows_of(&appearance),
            vec![
                (1, 2, LineVisibility::Filtered),
                (3, 5, LineVisibility::Filtered),
                (8, 8, LineVisibility::Filtered),
                (9, 9, LineVisibility::Hidden),
                (11, 11, LineVisibility::Filtered),
            ]
        );
    }

    #[test]
    fn a_hidden_stretch_that_reaches_past_the_end_of_the_range_stays_hidden() {
        let mut appearance = Appearance::default();
        appearance.set_rows(1, 5, &hidden());
        appearance.filter_hidden_rows(3, 9);
        assert_eq!(rows_of(&appearance), vec![(1, 5, LineVisibility::Hidden)]);
    }

    #[test]
    fn inserted_columns_take_displaced_attributes() {
        let mut appearance = Appearance::default();
        appearance.set_columns(1, 2, &tall(LineVisibility::Hidden));
        appearance.set_columns(4, 4, &hidden());
        appearance.insert_columns(2, 1);
        let columns: Vec<_> = appearance
            .runs(&appearance.cols)
            .map(|(first, last, attrs)| (first, last, attrs.clone()))
            .collect();
        assert_eq!(
            columns,
            vec![(1, 3, tall(LineVisibility::Hidden)), (5, 5, hidden())]
        );
    }

    #[test]
    fn inserted_columns_between_attributes_take_none() {
        let mut appearance = Appearance::default();
        appearance.set_columns(1, 2, &tall(LineVisibility::Hidden));
        appearance.set_columns(4, 4, &hidden());
        appearance.insert_columns(2, 1);
        appearance.insert_columns(4, 1);
        assert_eq!(appearance.column_attrs(4), None);
    }

    fn width(points: f64) -> LineAttrs {
        LineAttrs {
            size: Some(Size::Points(points)),
            custom: true,
            ..LineAttrs::default()
        }
    }

    fn hidden_width(points: f64) -> LineAttrs {
        LineAttrs {
            visibility: LineVisibility::Hidden,
            ..width(points)
        }
    }

    fn appearance_after_inserting_columns() -> Appearance {
        let mut appearance = Appearance::default();
        appearance.set_columns(3, 3, &hidden());
        appearance.set_columns(4, 4, &width(20.0));
        appearance.set_columns(5, 5, &width(30.0));
        appearance.insert_columns(3, 3);
        appearance
    }

    #[test]
    fn the_first_inserted_column_takes_the_attributes_of_its_place() {
        assert_eq!(
            appearance_after_inserting_columns().column_attrs(3),
            Some(&hidden())
        );
    }

    #[test]
    fn the_second_inserted_column_takes_the_width_of_its_place() {
        assert_eq!(
            appearance_after_inserting_columns().column_attrs(4),
            Some(&hidden_width(20.0))
        );
    }

    #[test]
    fn the_third_inserted_column_takes_the_width_of_its_place() {
        assert_eq!(
            appearance_after_inserting_columns().column_attrs(5),
            Some(&hidden_width(30.0))
        );
    }

    #[test]
    fn the_column_that_moved_keeps_its_hidden_attributes() {
        assert_eq!(
            appearance_after_inserting_columns().column_attrs(6),
            Some(&hidden())
        );
    }

    #[test]
    fn the_column_that_moved_keeps_its_width() {
        assert_eq!(
            appearance_after_inserting_columns().column_attrs(7),
            Some(&width(20.0))
        );
    }

    #[test]
    fn deleted_columns_move_later_attributes() {
        let mut appearance = Appearance::default();
        appearance.set_columns(1, 4, &hidden());
        appearance.delete_columns(2, 2);
        let columns: Vec<_> = appearance
            .runs(&appearance.cols)
            .map(|(first, last, attrs)| (first, last, attrs.clone()))
            .collect();
        assert_eq!(columns, vec![(1, 2, hidden())]);
    }

    #[test]
    fn inserted_columns_take_left_style() {
        let mut appearance = Appearance::default();
        appearance.set_style(CellPos { row: 0, col: 0 }, 7);
        appearance.set_style(CellPos { row: 0, col: 1 }, 8);
        appearance.insert_columns(1, 2);
        let styles: Vec<_> = appearance
            .styled_cells()
            .map(|(pos, id)| (pos.col, id))
            .collect();
        assert_eq!(styles, vec![(0, 7), (1, 7), (2, 7), (3, 8)]);
    }

    #[test]
    fn inserted_columns_take_the_column_style_of_the_left_one() {
        let styled = LineAttrs {
            style: Some(3),
            ..LineAttrs::default()
        };
        let mut appearance = Appearance::default();
        appearance.set_columns(1, 1, &styled);
        appearance.insert_columns(2, 1);
        appearance.insert_columns(1, 1);
        assert_eq!(
            (1..4)
                .map(|col| appearance.column_attrs(col).and_then(|attrs| attrs.style))
                .collect::<Vec<_>>(),
            vec![None, Some(3), Some(3)]
        );
    }

    #[test]
    fn rows_before_the_first_take_the_default_style_in_a_styled_column() {
        let styled = LineAttrs {
            style: Some(3),
            ..LineAttrs::default()
        };
        let mut appearance = Appearance::default();
        appearance.set_columns(1, 1, &styled);
        appearance.insert_rows(0, 2, 4);
        appearance.insert_rows(5, 1, 4);
        assert_eq!(
            appearance
                .styled_cells()
                .map(|(pos, id)| (pos.row, pos.col, id))
                .collect::<Vec<_>>(),
            vec![(0, 1, 4), (1, 1, 4)]
        );
    }

    #[test]
    fn equal_attributes_share_one_line_id() {
        let mut appearance = Appearance::default();
        appearance.set_row(0, &tall(LineVisibility::Shown));
        appearance.set_row(1, &tall(LineVisibility::Shown));
        appearance.set_row(2, &hidden());
        assert_eq!(appearance.lines.len(), 2);
    }

    #[test]
    fn rows_with_equal_attributes_join_one_run() {
        let mut appearance = Appearance::default();
        appearance.set_row(0, &tall(LineVisibility::Shown));
        appearance.set_row(1, &tall(LineVisibility::Shown));
        appearance.set_row(2, &hidden());
        assert_eq!(appearance.rows.iter().count(), 2);
    }
}
