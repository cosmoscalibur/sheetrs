//! Recalculation of the formulas of a workbook, as `LibreOffice` does when it loads it: the
//! formulas that are flagged stale are calculated again, and so are the volatile ones and those that
//! read them, each after the formulas it reads.

mod graph;
mod spills;

use sheetrs_core::{CellPos, ErrorKind, FormulaGrammar, Value, Workbook};

pub use graph::{Cone, Report};
pub use sheetrs_formula::Reach;

/// The warning that a calculation gives when the local clock reads UTC because the platform has no time zone to read.
pub(crate) const LOCAL_CLOCK_WARNING: &str =
    "the platform has no local time zone: the local clock reads UTC";

/// An offset from UTC, east of it, in whole minutes and under a day: the offsets that a clock at an offset can have.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct Offset(i16);

impl Offset {
    /// The offset of `minutes` east of UTC (west when it is negative), when it is under 24 hours.
    #[must_use]
    pub fn from_minutes(minutes: i16) -> Option<Self> {
        (minutes.unsigned_abs() < 24 * 60).then_some(Self(minutes))
    }

    /// The minutes east of UTC.
    #[must_use]
    pub fn minutes(self) -> i16 {
        self.0
    }
}

/// Where the moment of a calculation comes from, which `TODAY` and `NOW` give. The clocks of the system are read in
/// each call of `NOW` and `TODAY`.
#[derive(Debug, Clone, Copy, PartialEq)]
pub enum Clock {
    /// A serial date of the date system of the workbook with the time as its fraction, which every call gives.
    Fixed(f64),
    /// The clock of the system in local time: the time zone that the system the calculation runs
    /// on has, with the rules of its daylight saving time at that instant. A WebAssembly target has no zone
    /// that its host gives (neither `TZ` nor the zone files are read there), so it reads UTC and the
    /// [`Report`] of the calculation carries a warning.
    Local,
    /// The clock of the system in UTC.
    Utc,
    /// The clock of the system at a fixed offset from UTC.
    Offset(Offset),
}

impl Clock {
    /// The moment as a serial date of `date_system`, with microseconds as the finest part, and whether the local
    /// clock read UTC because the platform has no time zone.
    ///
    /// # Errors
    ///
    /// [`Error::Clock`] when the time of the system is before 1970 or its day is not a serial date of `date_system`,
    /// or when the target has no system clock.
    pub fn serial(self, date_system: sheetrs_core::DateSystem) -> Result<(f64, bool), Error> {
        if let Self::Fixed(serial) = self {
            return Ok((serial, false));
        }
        let elapsed = since_epoch()?;
        let seconds = i64::try_from(elapsed.as_secs()).map_err(|_| Error::Clock)?;
        let (offset, fell_to_utc) = match self {
            Self::Local => local_offset(seconds),
            Self::Offset(east) => (i64::from(east.minutes()) * 60, false),
            Self::Fixed(_) | Self::Utc => (0, false),
        };
        let local = seconds.checked_add(offset).ok_or(Error::Clock)?;
        let day = date_system
            .serial_of_epoch_day(local.div_euclid(86_400))
            .and_then(|serial| i32::try_from(serial).ok())
            .ok_or(Error::Clock)?;
        let seconds = u32::try_from(local.rem_euclid(86_400)).map_err(|_| Error::Clock)?;
        Ok((
            f64::from(day)
                + f64::from(seconds) / 86_400.0
                + f64::from(elapsed.subsec_micros()) / 8.64e10,
            fell_to_utc,
        ))
    }
}

/// The offset from UTC, in seconds, of the time zone of the system at the instant `seconds` after the Unix epoch, and
/// whether it is UTC because the platform has no time zone, or the instant is outside the range that `jiff` represents.
#[cfg(not(target_family = "wasm"))]
fn local_offset(seconds: i64) -> (i64, bool) {
    jiff::Timestamp::new(seconds, 0).map_or((0, true), |instant| {
        (
            i64::from(jiff::tz::TimeZone::system().to_offset(instant).seconds()),
            false,
        )
    })
}

#[cfg(target_family = "wasm")]
fn local_offset(_seconds: i64) -> (i64, bool) {
    (0, true)
}

/// The time since the Unix epoch that the system gives. A browser target has no system clock
/// that the standard library reads (`SystemTime::now` panics there), so the host gives the
/// moment with [`Clock::Fixed`] and this is an error.
#[cfg(not(all(target_arch = "wasm32", target_os = "unknown")))]
fn since_epoch() -> Result<std::time::Duration, Error> {
    std::time::SystemTime::now()
        .duration_since(std::time::UNIX_EPOCH)
        .map_err(|_| Error::Clock)
}

#[cfg(all(target_arch = "wasm32", target_os = "unknown"))]
fn since_epoch() -> Result<std::time::Duration, Error> {
    Err(Error::Clock)
}

/// What a recalculation needs besides the workbook.
#[derive(Debug, Clone, Copy)]
pub struct Options {
    /// The moment of the calculation.
    pub now: Clock,
    /// Whether every formula is calculated, as a forced calculation does, instead of the stale
    /// formulas, the volatile ones and those that read them, which is what opening a workbook
    /// calculates.
    pub all: bool,
}

/// Why a recalculation did not finish.
#[derive(Debug)]
pub enum Error {
    /// A result does not fit the tables of the workbook.
    Limit(sheetrs_core::LimitError),
    /// The thread that calculates could not be started.
    Thread(std::io::Error),
    /// A formula reads a chain of formulas longer than the calculation can follow.
    ChainTooLong,
    /// The time of the system is before 1970, or its day is not a serial date of the workbook.
    Clock,
}

impl std::fmt::Display for Error {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        match self {
            Self::Limit(error) => write!(formatter, "a result does not fit the workbook: {error}"),
            Self::Thread(error) => write!(formatter, "the calculation did not start: {error}"),
            Self::ChainTooLong => formatter.write_str("a chain of formulas is too long to follow"),
            Self::Clock => {
                formatter.write_str("the time of the system is not a date of the workbook")
            }
        }
    }
}

impl std::error::Error for Error {}

impl From<sheetrs_core::LimitError> for Error {
    fn from(error: sheetrs_core::LimitError) -> Self {
        Self::Limit(error)
    }
}

/// The error of a formula that reads itself.
const CIRCULAR: &str = "Err:522";

/// Calculates again the formulas of `workbook` that `LibreOffice` calculates again on load.
///
/// A formula whose text is not read keeps its value.
///
/// # Errors
///
/// [`Error`] when a result does not fit the tables of the workbook, when the calculation cannot
/// start or when a chain of formulas is too long.
pub fn recalculate(workbook: &mut Workbook, options: Options) -> Result<Report, Error> {
    let graph = graph::Graph::of(workbook);
    graph.run(workbook, options)
}

/// A run of operations on one workbook that keeps the dependencies between its formulas from one
/// question to the next, instead of reading every formula for each of them. The dependencies hold
/// while the formulas keep their text and their cells, or lose them to values: a caller that
/// writes formulas again, moves cells or changes the names calls [`Session::invalidate`] first.
#[derive(Default)]
pub struct Session {
    graph: Option<graph::Graph>,
}

impl Session {
    /// A session that has read no formulas yet.
    #[must_use]
    pub fn new() -> Self {
        Self::default()
    }

    /// Forgets the dependencies: the next question reads the formulas again.
    pub fn invalidate(&mut self) {
        self.graph = None;
    }

    /// The dependencies of `workbook`, read again when they are not at hand or do not fit.
    fn graph(&mut self, workbook: &Workbook) -> &graph::Graph {
        let fits = self
            .graph
            .as_mut()
            .is_some_and(|graph| graph.refresh(workbook));
        if !fits {
            self.graph = Some(graph::Graph::of(workbook));
        }
        self.graph.get_or_insert_with(|| graph::Graph::of(workbook))
    }

    /// Like [`recalculate`].
    ///
    /// # Errors
    ///
    /// The same as [`recalculate`].
    pub fn recalculate(
        &mut self,
        workbook: &mut Workbook,
        options: Options,
    ) -> Result<Report, Error> {
        self.graph(workbook);
        match &self.graph {
            Some(graph) => graph.run(workbook, options),
            None => recalculate(workbook, options),
        }
    }

    /// Like [`formulas_that_read`].
    #[must_use]
    pub fn formulas_that_read(
        &mut self,
        workbook: &Workbook,
        sheet: usize,
        first: CellPos,
        last: CellPos,
    ) -> Vec<(usize, CellPos)> {
        let mut found = self.graph(workbook).readers_of(
            sheet,
            (first.row.min(last.row), first.row.max(last.row)),
            (first.col.min(last.col), first.col.max(last.col)),
        );
        found.sort_unstable();
        found.dedup();
        found
    }

    /// The formulas that read a cell of any of the rectangles, each given as a sheet and its first
    /// and last cell: the formulas of [`formulas_that_read`] for all of them, but for those that only name a place, found in one pass.
    /// A formula that only names the place of a cell is not among them: a change of value does not
    /// change what it gives.
    #[must_use]
    pub fn formulas_that_read_any(
        &mut self,
        workbook: &Workbook,
        rectangles: &[(usize, CellPos, CellPos)],
    ) -> Vec<(usize, CellPos)> {
        let rectangles: Vec<graph::Rect> = rectangles
            .iter()
            .map(|(sheet, first, last)| {
                (
                    *sheet,
                    (first.row.min(last.row), first.row.max(last.row)),
                    (first.col.min(last.col), first.col.max(last.col)),
                )
            })
            .collect();
        self.graph(workbook).readers_of_any(&rectangles)
    }

    /// Like [`formulas_that_read_rows`].
    #[must_use]
    pub fn formulas_that_read_rows(
        &mut self,
        workbook: &Workbook,
        by_hand: bool,
        by_filter: bool,
        changed: Option<&[(usize, u32, u32)]>,
    ) -> Vec<(usize, CellPos)> {
        if !by_hand && !by_filter {
            return Vec::new();
        }
        let graph = self.graph(workbook);
        let mut found = Vec::new();
        if by_hand {
            found.extend(graph.hidden_rows_dependents(changed));
        }
        if by_filter {
            found.extend(graph.filtered_rows_dependents(changed));
        }
        found.sort_unstable();
        found.dedup();
        found
    }
}

/// The dependencies between the formulas of a workbook at one moment, for questions about what the
/// results of some cells depend on.
pub struct Dependencies {
    graph: graph::Graph,
}

impl Dependencies {
    /// Reads the formulas of `workbook`.
    #[must_use]
    pub fn of(workbook: &Workbook) -> Self {
        Self {
            graph: graph::Graph::of(workbook),
        }
    }

    /// The dependencies as bytes, for a workbook that has been calculated: the formulas that are
    /// due whatever changes (the volatile ones, those that read them and the loops) are written
    /// with them. [`Dependencies::from_bytes`] reads them back.
    #[must_use]
    pub fn to_bytes(&self) -> Vec<u8> {
        self.graph.to_bytes()
    }

    /// The dependencies that `bytes` hold for a workbook of `sheets` sheets, or `None` when they are
    /// not some that [`Dependencies::to_bytes`] wrote for one. They are for the workbook they were written from.
    #[must_use]
    pub fn from_bytes(bytes: &[u8], sheets: usize) -> Option<Self> {
        Some(Self {
            graph: graph::Graph::from_bytes(bytes, sheets)?,
        })
    }

    /// Calculates again the formulas that read the cells in `changed`, each a sheet and a
    /// rectangle from its first to its last cell, and those that read them in turn, and the ones
    /// that are due whatever changes. The formulas that do not depend on a changed cell keep their
    /// results: it is the calculation that follows a change in a workbook that was calculated.
    /// `workbook` is the one the dependencies were read from, or read back with the same formulas.
    ///
    /// # Errors
    ///
    /// The same as [`recalculate`].
    pub fn recalculate_changed(
        &self,
        workbook: &mut Workbook,
        changed: &[(usize, CellPos, CellPos)],
        now: Clock,
    ) -> Result<Report, Error> {
        self.recalculate_after(workbook, changed, now, true)
    }

    /// Calculates what [`Dependencies::recalculate_changed`] does, for the cells of `changed` that hold the inputs of a
    /// run: a dynamic array that reads them is calculated whole, as it is in a workbook that is opened with the inputs
    /// in it, where `recalculate_changed` gives a frozen array its first cell only.
    ///
    /// # Errors
    ///
    /// The same as [`recalculate`].
    pub fn recalculate_inputs(
        &self,
        workbook: &mut Workbook,
        changed: &[(usize, CellPos, CellPos)],
        now: Clock,
    ) -> Result<Report, Error> {
        self.recalculate_after(workbook, changed, now, false)
    }

    fn recalculate_after(
        &self,
        workbook: &mut Workbook,
        changed: &[(usize, CellPos, CellPos)],
        now: Clock,
        edited: bool,
    ) -> Result<Report, Error> {
        let rectangles: Vec<graph::Rect> = changed
            .iter()
            .map(|(sheet, first, last)| {
                (
                    *sheet,
                    (first.row.min(last.row), first.row.max(last.row)),
                    (first.col.min(last.col), first.col.max(last.col)),
                )
            })
            .collect();
        let due = self.graph.due_after(workbook, &rectangles, true);
        let touched = self.graph.find_touched_arrays(workbook, &rectangles);
        self.graph.run_due(
            workbook,
            now,
            &due,
            if edited {
                graph::Pass::Edit(&touched)
            } else {
                graph::Pass::Opening
            },
        )
    }

    /// Calculates every formula, as [`recalculate`] does with `all` set, with the dependencies that
    /// were read instead of reading the formulas again. `workbook` is the one the dependencies were
    /// read from, or read back with the same formulas.
    ///
    /// # Errors
    ///
    /// The same as [`recalculate`].
    pub fn recalculate_all(&self, workbook: &mut Workbook, now: Clock) -> Result<Report, Error> {
        self.graph.run(workbook, Options { now, all: true })
    }

    /// What the results of the formulas in the rectangle from `first` to `last` of the sheet at
    /// index `sheet` depend on, through the formulas they read in turn. `workbook` is the one the
    /// dependencies were read from.
    #[must_use]
    pub fn cone(&self, workbook: &Workbook, sheet: usize, first: CellPos, last: CellPos) -> Cone {
        self.cone_of(workbook, &[(sheet, first, last)])
    }

    /// What the results of the formulas in any of the rectangles depend on, each given as a sheet
    /// and its first and last cell, found in one walk: the same as [`Dependencies::cone`] for each
    /// of them put together, at the cost of one.
    #[must_use]
    pub fn cone_of(&self, workbook: &Workbook, rectangles: &[(usize, CellPos, CellPos)]) -> Cone {
        let seeds: Vec<graph::Rect> = rectangles
            .iter()
            .map(|(sheet, first, last)| {
                (
                    *sheet,
                    (first.row.min(last.row), first.row.max(last.row)),
                    (first.col.min(last.col), first.col.max(last.col)),
                )
            })
            .collect();
        self.graph.cone(workbook, &seeds)
    }
}

/// The formulas of `workbook` that read a cell of the rectangle from `first` to `last` of the sheet
/// at index `sheet`, whatever the cell holds, by the sheet and the cell they hold (the first cell
/// of an array formula). They are the formulas that change what they read when the cells of the
/// rectangle are replaced; the ones that read those in turn are the readers of a stale formula.
#[must_use]
pub fn formulas_that_read(
    workbook: &Workbook,
    sheet: usize,
    first: CellPos,
    last: CellPos,
) -> Vec<(usize, CellPos)> {
    Session::new().formulas_that_read(workbook, sheet, first, last)
}

/// The circular references of `workbook`, found in the graph of dependencies that [`recalculate`]
/// builds, without calculating: the groups of formulas that read each other, directly or through
/// other formulas, each as the sheet and the cell of its formulas (the first cell of an array
/// formula) in ascending order, the groups in ascending order of their first formula. A formula
/// that reads only itself is a group of its own.
///
/// A formula reads the cells its text names, through ranges, other sheets, defined names and the
/// cells of arrays, whatever branch or lookup reads them when it is calculated; the cells whose
/// place is the only thing looked at (`ROW`, `COLUMN`, `ISFORMULA`, ...) are not read, and of the
/// cells `INDIRECT` and `OFFSET` point to only those written in their arguments are known. The
/// calculation finds a loop when it reads the cells, so a group whose loop goes through a branch
/// that is not taken, or past the key a lookup stops at, is not `Err:522` there, and a loop through
/// a cell that `INDIRECT` or `OFFSET` point to and do not name is `Err:522` and in no group. With
/// iteration on, a group is calculated round after round instead.
#[must_use]
pub fn find_circular_references(workbook: &Workbook) -> Vec<Vec<(usize, CellPos)>> {
    let graph = graph::Graph::of(workbook);
    let mut groups: Vec<Vec<(usize, CellPos)>> = graph
        .find_circular_groups()
        .into_iter()
        .map(|group| {
            let mut places: Vec<(usize, CellPos)> =
                group.into_iter().map(|id| graph.find_place(id)).collect();
            places.sort_unstable();
            places
        })
        .collect();
    groups.sort_unstable();
    groups
}

/// The formulas of `workbook` whose result changes when rows are hidden or shown, by the sheet and
/// the cell they hold (the first cell of an array formula), from one graph of the workbook.
///
/// With `by_hand`, those that call `SUBTOTAL` with a code from 101 to 111 or `AGGREGATE` with an
/// option that leaves out hidden rows, and those that read them, directly or through others. With
/// `by_filter`, those that call `SUBTOTAL` with a code from 1 to 11 or from 101 to 111, or
/// `AGGREGATE` with an option that leaves out hidden rows, and those that read them. A code or an
/// option that is not a number written in the formula counts as one that leaves them out. A
/// formula that both kinds change is listed once.
///
/// `changed` are the rows that changed, each as its sheet and its first and last row: of the
/// formulas that depend on which rows are hidden, only those that read some of them are listed.
/// With `None`, any rows count.
#[must_use]
pub fn formulas_that_read_rows(
    workbook: &Workbook,
    by_hand: bool,
    by_filter: bool,
    changed: Option<&[(usize, u32, u32)]>,
) -> Vec<(usize, CellPos)> {
    Session::new().formulas_that_read_rows(workbook, by_hand, by_filter, changed)
}

/// The dialect that the formulas of a workbook are written in.
pub(crate) fn dialect(workbook: &Workbook) -> sheetrs_formula::Dialect {
    match workbook.formula_grammar() {
        FormulaGrammar::OpenFormula => sheetrs_formula::Dialect::OpenFormula,
        FormulaGrammar::Ooxml | FormulaGrammar::Native => sheetrs_formula::Dialect::Ooxml,
    }
}

pub(crate) fn circular() -> Value {
    Value::Error(ErrorKind::Other(CIRCULAR.into()))
}
