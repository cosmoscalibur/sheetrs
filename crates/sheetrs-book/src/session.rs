//! A workbook and the operations that wait to run on it, which each binding wraps.

use sheetrs_core::{DateSystem, Workbook};
use sheetrs_ops::{Book, Clipboard, Clock, Stats, parse_address};

use crate::{Error, Format, Value, read, values, write};

enum State {
    Ready(Box<Workbook>),
    Planned(Box<Book>),
    /// A run of operations failed, and the workbook it was changing is gone.
    Failed,
}

/// A workbook opened from bytes, whose operations wait in the order they are added.
pub struct Session {
    state: State,
    format: Format,
    date_system: DateSystem,
    clipboard: Clipboard,
}

impl Session {
    /// Opens `bytes` as [`read`] does.
    ///
    /// # Errors
    ///
    /// The same as [`read`].
    pub fn open(bytes: &[u8], csv_sheet: &str) -> Result<Self, Error> {
        let (workbook, format) = read(bytes, csv_sheet)?;
        Ok(Self {
            date_system: workbook.date_system(),
            state: State::Ready(Box::new(workbook)),
            format,
            clipboard: Clipboard::new(),
        })
    }

    /// The format the workbook was opened from, the one it is written in.
    #[must_use]
    pub fn format(&self) -> Format {
        self.format
    }

    /// The number of operations waiting to run.
    #[must_use]
    pub fn pending(&self) -> usize {
        match &self.state {
            State::Planned(plan) => plan.operations().len(),
            State::Ready(_) | State::Failed => 0,
        }
    }

    /// The clock that gives the instant `milliseconds` after the Unix epoch, in UTC, for a host
    /// without a clock that the engine reads, such as a browser.
    ///
    /// # Errors
    ///
    /// [`Error::Moment`] when the instant is outside the years 1 to 9999.
    pub fn clock_at(&self, milliseconds: f64) -> Result<Clock, Error> {
        let serial_of = |serial: Option<i64>| {
            serial
                .and_then(|serial| i32::try_from(serial).ok())
                .map(f64::from)
                .ok_or(Error::Moment)
        };
        let epoch = serial_of(self.date_system.serial_of_epoch_day(0))?;
        let first = serial_of(self.date_system.serial_of_date(1, 1, 1))?;
        let past = serial_of(self.date_system.serial_of_date(9999, 12, 31))? + 1.0;
        let serial = epoch + milliseconds / 86_400_000.0;
        if (first..past).contains(&serial) {
            Ok(Clock::Fixed(serial))
        } else {
            Err(Error::Moment)
        }
    }

    /// Adds what `operation` pushes to the plan.
    ///
    /// # Errors
    ///
    /// [`Error::Failed`] after a run that failed.
    pub fn plan(&mut self, operation: impl FnOnce(Book) -> Book) -> Result<(), Error> {
        let plan = match std::mem::replace(&mut self.state, State::Failed) {
            State::Ready(workbook) => Book::new(*workbook).with_clipboard(self.clipboard.clone()),
            State::Planned(plan) => *plan,
            State::Failed => return Err(Error::Failed),
        };
        self.state = State::Planned(Box::new(operation(plan)));
        Ok(())
    }

    /// Adds what `operation` pushes for `address`, which is read now, so that an address that
    /// cannot be read does not wait in the plan, where only a run that fails would report it.
    ///
    /// # Errors
    ///
    /// [`Error::Address`], or the same as [`Session::plan`].
    pub fn plan_at(
        &mut self,
        address: &str,
        operation: impl FnOnce(Book) -> Book,
    ) -> Result<(), Error> {
        parse_address(address)?;
        self.plan(operation)
    }

    /// Runs the waiting operations, if any, with the moment `now`.
    ///
    /// # Errors
    ///
    /// The error of the first operation that fails, after which the workbook is gone.
    pub fn run(&mut self, now: Clock) -> Result<Stats, Error> {
        let (workbook, stats) = match std::mem::replace(&mut self.state, State::Failed) {
            State::Ready(workbook) => {
                self.state = State::Ready(workbook);
                return Ok(Stats::default());
            }
            State::Planned(plan) => plan.apply(now)?,
            State::Failed => return Err(Error::Failed),
        };
        self.state = State::Ready(Box::new(workbook));
        Ok(stats)
    }

    /// The values of the cells that `address` names, as [`values`] does.
    ///
    /// # Errors
    ///
    /// [`Error::PendingOperations`] while operations wait, [`Error::Failed`], or the same as
    /// [`values`].
    pub fn values(&self, address: &str) -> Result<Vec<Vec<Value>>, Error> {
        match &self.state {
            State::Ready(workbook) => values(workbook, address),
            State::Planned(_) => Err(Error::PendingOperations),
            State::Failed => Err(Error::Failed),
        }
    }

    /// Runs the waiting operations and writes the workbook in its format.
    ///
    /// # Errors
    ///
    /// The same as [`Session::run`] and [`write`].
    pub fn written(&mut self, now: Clock) -> Result<(Stats, Vec<u8>), Error> {
        let stats = self.run(now)?;
        match &self.state {
            State::Ready(workbook) => Ok((stats, write(workbook, self.format)?)),
            State::Planned(_) | State::Failed => Err(Error::Failed),
        }
    }
}
