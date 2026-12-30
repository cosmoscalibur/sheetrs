//! The Python module `sheetrs`: the `Book` of `sheetrs-ops`, opened and saved as bytes.

mod selection;

use std::path::PathBuf;

use pyo3::create_exception;
use pyo3::exceptions::{PyException, PyOSError, PyValueError};
use pyo3::prelude::*;
use pyo3::types::{PyBytes, PyInt, PyList};
use sheetrs_book::{Format, Session, Value};
use sheetrs_ops::{Clock, parse_address};

use selection::Selection;

create_exception!(
    sheetrs,
    Error,
    PyException,
    "A workbook or an operation that cannot be read or run."
);
create_exception!(
    sheetrs,
    PendingOperationsError,
    Error,
    "A read of a book whose operations have not run."
);

/// The clock of a serial date, or of the system in UTC.
fn clock(now: Option<f64>) -> Clock {
    now.map_or(Clock::Utc, Clock::Fixed)
}

/// An error value of a cell, as files write it (`#DIV/0!`).
#[pyclass(module = "sheetrs", frozen, eq, hash)]
#[derive(Debug, PartialEq, Eq, Hash)]
struct CellError {
    #[pyo3(get)]
    code: String,
}

#[pymethods]
impl CellError {
    #[new]
    fn new(code: String) -> Self {
        Self { code }
    }

    fn __repr__(&self) -> String {
        format!("CellError('{}')", self.code)
    }

    fn __str__(&self) -> &str {
        &self.code
    }
}

/// What a run of operations did.
#[pyclass(module = "sheetrs", frozen, get_all)]
#[derive(Debug)]
struct Stats {
    /// The places, among the operations run, of those that the office ignores without an error.
    unchanged: Vec<usize>,
    /// The operations applied.
    operations: usize,
    /// The formulas calculated, counted over every calculation.
    calculated: usize,
    /// The formulas that read themselves, counted over every calculation.
    circular: usize,
}

impl From<sheetrs_ops::Stats> for Stats {
    fn from(stats: sheetrs_ops::Stats) -> Self {
        Self {
            unchanged: stats.unchanged,
            operations: stats.operations,
            calculated: stats.calculated,
            circular: stats.circular,
        }
    }
}

#[derive(FromPyObject)]
enum Source<'py> {
    Bytes(Bound<'py, PyBytes>),
    Path(PathBuf),
}

/// A workbook and the operations that wait to run on it, in the order of the calls.
#[pyclass(module = "sheetrs")]
struct Book {
    session: Session,
}

impl Book {
    /// Adds what `operation` pushes to the plan.
    fn plan(
        &mut self,
        operation: impl FnOnce(sheetrs_ops::Book) -> sheetrs_ops::Book,
    ) -> PyResult<()> {
        self.session.plan(operation).map_err(failure)
    }

    /// Adds what `operation` pushes for `address`.
    fn plan_at(
        &mut self,
        address: &str,
        operation: impl FnOnce(sheetrs_ops::Book) -> sheetrs_ops::Book,
    ) -> PyResult<()> {
        self.session.plan_at(address, operation).map_err(failure)
    }

    /// Runs the waiting operations, if any.
    fn run(&mut self, now: Option<f64>) -> PyResult<Stats> {
        self.session
            .run(clock(now))
            .map(Stats::from)
            .map_err(failure)
    }
}

/// The Python exception of `error`.
fn failure(error: impl Into<sheetrs_book::Error>) -> PyErr {
    let error = error.into();
    match error {
        sheetrs_book::Error::PendingOperations => {
            PendingOperationsError::new_err(error.to_string())
        }
        _ => Error::new_err(error.to_string()),
    }
}

#[pymethods]
impl Book {
    /// Opens the workbook of a path or of bytes; the format is the one that the content has.
    /// `csv_sheet` names the sheet of delimited text, the stem of the file by default.
    #[new]
    #[pyo3(signature = (source, csv_sheet=None))]
    fn new(source: &Bound<'_, PyAny>, csv_sheet: Option<&str>) -> PyResult<Self> {
        let source: Source<'_> = source.extract()?;
        let read_from;
        let (bytes, stem) = match &source {
            Source::Bytes(bytes) => (bytes.as_bytes(), None),
            Source::Path(path) => {
                read_from = std::fs::read(path).map_err(|failure| {
                    PyOSError::new_err(format!("{}: {failure}", path.display()))
                })?;
                let stem = path.file_stem().and_then(|stem| stem.to_str());
                (read_from.as_slice(), stem)
            }
        };
        let sheet = csv_sheet.or(stem).unwrap_or("Sheet1");
        Ok(Self {
            session: Session::open(bytes, sheet).map_err(failure)?,
        })
    }

    /// `"xlsx"`, `"ods"` or `"csv"`.
    #[getter]
    fn format(&self) -> &'static str {
        self.session.format().extension()
    }

    /// The number of operations waiting to run.
    #[getter]
    fn pending(&self) -> usize {
        self.session.pending()
    }

    /// What the operations after this call act on.
    fn select(slf: Py<Self>, address: &str) -> PyResult<Selection> {
        parse_address(address).map_err(failure)?;
        Ok(Selection::new(slf, address))
    }

    fn delete_rows<'py>(
        mut slf: PyRefMut<'py, Self>,
        address: &str,
    ) -> PyResult<PyRefMut<'py, Self>> {
        slf.plan_at(address, |plan| plan.delete_rows(address))?;
        Ok(slf)
    }

    fn delete_columns<'py>(
        mut slf: PyRefMut<'py, Self>,
        address: &str,
    ) -> PyResult<PyRefMut<'py, Self>> {
        slf.plan_at(address, |plan| plan.delete_columns(address))?;
        Ok(slf)
    }

    fn insert_rows<'py>(
        mut slf: PyRefMut<'py, Self>,
        address: &str,
    ) -> PyResult<PyRefMut<'py, Self>> {
        slf.plan_at(address, |plan| plan.insert_rows(address))?;
        Ok(slf)
    }

    fn insert_columns<'py>(
        mut slf: PyRefMut<'py, Self>,
        address: &str,
    ) -> PyResult<PyRefMut<'py, Self>> {
        slf.plan_at(address, |plan| plan.insert_columns(address))?;
        Ok(slf)
    }

    /// Adds an empty sheet at `position`, counted from zero.
    fn add_sheet<'py>(
        mut slf: PyRefMut<'py, Self>,
        name: &str,
        position: usize,
    ) -> PyResult<PyRefMut<'py, Self>> {
        slf.plan(|plan| plan.add_sheet(name, position))?;
        Ok(slf)
    }

    fn delete_sheet<'py>(
        mut slf: PyRefMut<'py, Self>,
        name: &str,
    ) -> PyResult<PyRefMut<'py, Self>> {
        slf.plan(|plan| plan.delete_sheet(name))?;
        Ok(slf)
    }

    fn rename_sheet<'py>(
        mut slf: PyRefMut<'py, Self>,
        sheet: &str,
        name: &str,
    ) -> PyResult<PyRefMut<'py, Self>> {
        slf.plan(|plan| plan.rename_sheet(sheet, name))?;
        Ok(slf)
    }

    fn hide_sheet<'py>(mut slf: PyRefMut<'py, Self>, name: &str) -> PyResult<PyRefMut<'py, Self>> {
        slf.plan(|plan| plan.hide_sheet(name))?;
        Ok(slf)
    }

    fn show_sheet<'py>(mut slf: PyRefMut<'py, Self>, name: &str) -> PyResult<PyRefMut<'py, Self>> {
        slf.plan(|plan| plan.show_sheet(name))?;
        Ok(slf)
    }

    /// Moves `sheet` to `position`, counted from zero.
    fn move_sheet<'py>(
        mut slf: PyRefMut<'py, Self>,
        sheet: &str,
        position: usize,
    ) -> PyResult<PyRefMut<'py, Self>> {
        slf.plan(|plan| plan.move_sheet(sheet, position))?;
        Ok(slf)
    }

    fn add_name<'py>(
        mut slf: PyRefMut<'py, Self>,
        name: &str,
        expression: &str,
    ) -> PyResult<PyRefMut<'py, Self>> {
        slf.plan(|plan| plan.add_name(name, expression))?;
        Ok(slf)
    }

    fn rename_name<'py>(
        mut slf: PyRefMut<'py, Self>,
        name: &str,
        new_name: &str,
    ) -> PyResult<PyRefMut<'py, Self>> {
        slf.plan(|plan| plan.rename_name(name, new_name))?;
        Ok(slf)
    }

    /// Copies `sheet` to `position`, counted from zero, named `name` or as the office names it.
    #[pyo3(signature = (sheet, name, position))]
    fn duplicate_sheet<'py>(
        mut slf: PyRefMut<'py, Self>,
        sheet: &str,
        name: Option<&str>,
        position: usize,
    ) -> PyResult<PyRefMut<'py, Self>> {
        slf.plan(|plan| plan.duplicate_sheet(sheet, name, position))?;
        Ok(slf)
    }

    /// Calculates the formulas that are due; `now` is a serial date, the clock in UTC by default.
    #[pyo3(signature = (now=None))]
    fn calculate(mut slf: PyRefMut<'_, Self>, now: Option<f64>) -> PyResult<PyRefMut<'_, Self>> {
        slf.plan(|plan| plan.calculate(clock(now)))?;
        Ok(slf)
    }

    /// Calculates every formula.
    #[pyo3(signature = (now=None))]
    fn calculate_all(
        mut slf: PyRefMut<'_, Self>,
        now: Option<f64>,
    ) -> PyResult<PyRefMut<'_, Self>> {
        slf.plan(|plan| plan.calculate_all(clock(now)))?;
        Ok(slf)
    }

    /// Runs the waiting operations, calculating what needs it.
    #[pyo3(signature = (now=None))]
    fn apply(&mut self, now: Option<f64>) -> PyResult<Stats> {
        self.run(now)
    }

    /// The values of the cells of `address` by rows: `None`, `float`, `int` for a whole number,
    /// `bool`, `str` or `CellError`.
    fn values<'py>(&self, py: Python<'py>, address: &str) -> PyResult<Bound<'py, PyList>> {
        let rows = self.session.values(address).map_err(failure)?;
        let rows = rows
            .into_iter()
            .map(|row| {
                let cells = row
                    .into_iter()
                    .map(|value| python_value(py, value))
                    .collect::<PyResult<Vec<_>>>()?;
                PyList::new(py, cells)
            })
            .collect::<PyResult<Vec<_>>>()?;
        PyList::new(py, rows)
    }

    /// Runs the waiting operations and writes the workbook to `path`, whose extension is that of
    /// the format it was opened from.
    #[pyo3(signature = (path, now=None))]
    fn save(&mut self, path: PathBuf, now: Option<f64>) -> PyResult<Stats> {
        let extension = path.extension().and_then(|extension| extension.to_str());
        let format = self.session.format();
        if extension.and_then(Format::of_extension) != Some(format) {
            return Err(PyValueError::new_err(format!(
                "a workbook is written in the format it was opened from, a .{} file",
                format.extension()
            )));
        }
        let (stats, bytes) = self.session.written(clock(now)).map_err(failure)?;
        let shown = path.display().to_string();
        std::fs::write(path, bytes)
            .map_err(|failure| PyOSError::new_err(format!("{shown}: {failure}")))?;
        Ok(stats.into())
    }

    /// Runs the waiting operations and gives the workbook as bytes, in the format it was opened
    /// from; `apply` first says what the operations did.
    #[pyo3(name = "to_bytes", signature = (now=None))]
    fn run_into_bytes<'py>(
        &mut self,
        py: Python<'py>,
        now: Option<f64>,
    ) -> PyResult<Bound<'py, PyBytes>> {
        let (_, bytes) = self.session.written(clock(now)).map_err(failure)?;
        Ok(PyBytes::new(py, &bytes))
    }
}

/// The largest magnitude up to which every whole number is a `float`.
const EXACT_INTEGERS: f64 = 9_007_199_254_740_992.0;

fn python_value(py: Python<'_>, value: Value) -> PyResult<Py<PyAny>> {
    Ok(match value {
        Value::Empty => py.None(),
        Value::Number(number) if number.fract() == 0.0 && number.abs() < EXACT_INTEGERS => {
            // Python makes the `int` of a whole `float`, with no conversion here to lose digits.
            py.get_type::<PyInt>().call1((number,))?.unbind()
        }
        Value::Number(number) => number.into_pyobject(py)?.into_any().unbind(),
        Value::Bool(flag) => flag.into_pyobject(py)?.to_owned().into_any().unbind(),
        Value::Text(text) => text.into_pyobject(py)?.into_any().unbind(),
        Value::Error(code) => Py::new(py, CellError { code })?.into_any(),
    })
}

#[pymodule]
fn sheetrs(module: &Bound<'_, PyModule>) -> PyResult<()> {
    let py = module.py();
    module.add_class::<Book>()?;
    module.add_class::<Selection>()?;
    module.add_class::<CellError>()?;
    module.add_class::<Stats>()?;
    module.add("Error", py.get_type::<Error>())?;
    module.add(
        "PendingOperationsError",
        py.get_type::<PendingOperationsError>(),
    )?;
    Ok(())
}
