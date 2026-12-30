//! The JavaScript classes of `SheetRS`: the `Book` of `sheetrs-ops`, opened and written as bytes.
//! A browser has no clock that the engine reads, so whoever runs the operations gives the moment,
//! as `Date.now()` does.

mod search;
mod selection;

use std::cell::RefCell;
use std::rc::Rc;

use sheetrs_book::{Session, Value};
use sheetrs_ops::Clock;
use wasm_bindgen::prelude::*;

pub use search::Search;
pub use selection::Selection;

/// The `JavaScript` error of `error`.
fn failure(error: impl Into<sheetrs_book::Error>) -> JsError {
    let error = error.into();
    JsError::new(&error.to_string())
}

/// An error value of a cell, as files write it (`#DIV/0!`).
#[wasm_bindgen(getter_with_clone, inspectable)]
pub struct CellError {
    #[wasm_bindgen(readonly)]
    pub code: String,
}

/// What a run of operations did.
#[wasm_bindgen(getter_with_clone, inspectable)]
pub struct Stats {
    /// The places, among the operations run, of those that the office ignores without an error.
    #[wasm_bindgen(readonly)]
    pub unchanged: Vec<usize>,
    /// The operations applied.
    #[wasm_bindgen(readonly)]
    pub operations: usize,
    /// The formulas calculated, counted over every calculation.
    #[wasm_bindgen(readonly)]
    pub calculated: usize,
    /// The formulas that read themselves, counted over every calculation.
    #[wasm_bindgen(readonly)]
    pub circular: usize,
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

/// A workbook and the operations that wait to run on it, in the order of the calls. The objects
/// that a chain of calls gives share the workbook, which is released when all of them are.
#[wasm_bindgen]
pub struct Book {
    session: Rc<RefCell<Session>>,
}

impl Book {
    /// Another handle on the same workbook, which the calls of a chain give back.
    fn handle(&self) -> Self {
        Self {
            session: Rc::clone(&self.session),
        }
    }

    /// Adds what `operation` pushes to the plan.
    fn plan(
        &self,
        operation: impl FnOnce(sheetrs_ops::Book) -> sheetrs_ops::Book,
    ) -> Result<Self, JsError> {
        self.session.borrow_mut().plan(operation).map_err(failure)?;
        Ok(self.handle())
    }

    /// Adds what `operation` pushes for `address`.
    fn plan_at(
        &self,
        address: &str,
        operation: impl FnOnce(sheetrs_ops::Book) -> sheetrs_ops::Book,
    ) -> Result<Self, JsError> {
        self.session
            .borrow_mut()
            .plan_at(address, operation)
            .map_err(failure)?;
        Ok(self.handle())
    }
}

#[wasm_bindgen]
impl Book {
    /// Opens the workbook of `bytes`; the format is the one that the content has. `csv_sheet` names
    /// the sheet of delimited text.
    ///
    /// # Errors
    ///
    /// The bytes are no workbook that can be read.
    #[wasm_bindgen(constructor)]
    pub fn new(bytes: &[u8], csv_sheet: Option<String>) -> Result<Book, JsError> {
        // An `ArrayBuffer` passed as is arrives as no bytes.
        if bytes.is_empty() {
            return Err(JsError::new("no bytes: give a Uint8Array with the file"));
        }
        let sheet = csv_sheet.unwrap_or_else(|| "Sheet1".to_owned());
        let session = Session::open(bytes, &sheet).map_err(failure)?;
        Ok(Self {
            session: Rc::new(RefCell::new(session)),
        })
    }

    /// `"xlsx"`, `"ods"` or `"csv"`.
    #[wasm_bindgen(getter)]
    #[must_use]
    pub fn format(&self) -> String {
        self.session.borrow().format().extension().to_owned()
    }

    /// The number of operations waiting to run.
    #[wasm_bindgen(getter)]
    #[must_use]
    pub fn pending(&self) -> usize {
        self.session.borrow().pending()
    }

    /// What the operations after this call act on.
    ///
    /// # Errors
    ///
    /// The address cannot be read.
    pub fn select(&self, address: &str) -> Result<Selection, JsError> {
        Selection::new(self.handle(), address)
    }

    /// Deletes the rows of `address`.
    ///
    /// # Errors
    ///
    /// The address cannot be read, or a run of operations failed before.
    #[wasm_bindgen(js_name = deleteRows)]
    pub fn delete_rows(&self, address: &str) -> Result<Book, JsError> {
        self.plan_at(address, |plan| plan.delete_rows(address))
    }

    /// Deletes the columns of `address`.
    ///
    /// # Errors
    ///
    /// The address cannot be read, or a run of operations failed before.
    #[wasm_bindgen(js_name = deleteColumns)]
    pub fn delete_columns(&self, address: &str) -> Result<Book, JsError> {
        self.plan_at(address, |plan| plan.delete_columns(address))
    }

    /// Inserts rows before those of `address`.
    ///
    /// # Errors
    ///
    /// The address cannot be read, or a run of operations failed before.
    #[wasm_bindgen(js_name = insertRows)]
    pub fn insert_rows(&self, address: &str) -> Result<Book, JsError> {
        self.plan_at(address, |plan| plan.insert_rows(address))
    }

    /// Inserts columns before those of `address`.
    ///
    /// # Errors
    ///
    /// The address cannot be read, or a run of operations failed before.
    #[wasm_bindgen(js_name = insertColumns)]
    pub fn insert_columns(&self, address: &str) -> Result<Book, JsError> {
        self.plan_at(address, |plan| plan.insert_columns(address))
    }

    /// Adds an empty sheet at `position`, counted from zero.
    ///
    /// # Errors
    ///
    /// A run of operations failed before.
    #[wasm_bindgen(js_name = addSheet)]
    pub fn add_sheet(&self, name: &str, position: f64) -> Result<Book, JsError> {
        let position = place(position)?;
        self.plan(|plan| plan.add_sheet(name, position))
    }

    /// Deletes a sheet.
    ///
    /// # Errors
    ///
    /// A run of operations failed before.
    #[wasm_bindgen(js_name = deleteSheet)]
    pub fn delete_sheet(&self, name: &str) -> Result<Book, JsError> {
        self.plan(|plan| plan.delete_sheet(name))
    }

    /// Renames `sheet` to `name`.
    ///
    /// # Errors
    ///
    /// A run of operations failed before.
    #[wasm_bindgen(js_name = renameSheet)]
    pub fn rename_sheet(&self, sheet: &str, name: &str) -> Result<Book, JsError> {
        self.plan(|plan| plan.rename_sheet(sheet, name))
    }

    /// Hides a sheet.
    ///
    /// # Errors
    ///
    /// A run of operations failed before.
    #[wasm_bindgen(js_name = hideSheet)]
    pub fn hide_sheet(&self, name: &str) -> Result<Book, JsError> {
        self.plan(|plan| plan.hide_sheet(name))
    }

    /// Shows a hidden sheet.
    ///
    /// # Errors
    ///
    /// A run of operations failed before.
    #[wasm_bindgen(js_name = showSheet)]
    pub fn show_sheet(&self, name: &str) -> Result<Book, JsError> {
        self.plan(|plan| plan.show_sheet(name))
    }

    /// Copies `sheet` to `position`, counted from zero, named `name` or as the office names it.
    ///
    /// # Errors
    ///
    /// A run of operations failed before.
    #[wasm_bindgen(js_name = duplicateSheet)]
    pub fn duplicate_sheet(
        &self,
        sheet: &str,
        name: Option<String>,
        position: f64,
    ) -> Result<Book, JsError> {
        let position = place(position)?;
        self.plan(move |plan| plan.duplicate_sheet(sheet, name.as_deref(), position))
    }

    /// Moves `sheet` to `position`, counted from zero.
    ///
    /// # Errors
    ///
    /// A run of operations failed before.
    #[wasm_bindgen(js_name = moveSheet)]
    pub fn move_sheet(&self, sheet: &str, position: f64) -> Result<Book, JsError> {
        let position = place(position)?;
        self.plan(|plan| plan.move_sheet(sheet, position))
    }

    /// Defines a name for `expression`.
    ///
    /// # Errors
    ///
    /// A run of operations failed before.
    #[wasm_bindgen(js_name = addName)]
    pub fn add_name(&self, name: &str, expression: &str) -> Result<Book, JsError> {
        self.plan(|plan| plan.add_name(name, expression))
    }

    /// Renames a defined name.
    ///
    /// # Errors
    ///
    /// A run of operations failed before.
    #[wasm_bindgen(js_name = renameName)]
    pub fn rename_name(&self, name: &str, new_name: &str) -> Result<Book, JsError> {
        self.plan(|plan| plan.rename_name(name, new_name))
    }

    /// Calculates the formulas that are due, at `now` milliseconds after the Unix epoch.
    ///
    /// # Errors
    ///
    /// `now` is no date of the workbook, or a run failed before.
    pub fn calculate(&self, now: Option<f64>) -> Result<Book, JsError> {
        let clock = moment(&self.session.borrow(), now)?;
        self.plan(|plan| plan.calculate(clock))
    }

    /// Calculates every formula.
    ///
    /// # Errors
    ///
    /// `now` is no date of the workbook, or a run failed before.
    #[wasm_bindgen(js_name = calculateAll)]
    pub fn calculate_all(&self, now: Option<f64>) -> Result<Book, JsError> {
        let clock = moment(&self.session.borrow(), now)?;
        self.plan(|plan| plan.calculate_all(clock))
    }

    /// Runs the waiting operations, calculating what needs it.
    ///
    /// # Errors
    ///
    /// `now` is no date of the workbook, or an operation fails, after which the workbook is gone.
    pub fn apply(&self, now: Option<f64>) -> Result<Stats, JsError> {
        let mut session = self.session.borrow_mut();
        let clock = moment(&session, now)?;
        Ok(session.run(clock).map_err(failure)?.into())
    }

    /// The values of the cells of `address` by rows: `null`, a number, a boolean, a string or a
    /// `CellError`.
    ///
    /// # Errors
    ///
    /// The address cannot be read, operations are waiting, or a run failed before.
    pub fn values(&self, address: &str) -> Result<JsValue, JsError> {
        let rows = self.session.borrow().values(address).map_err(failure)?;
        let rows: Vec<JsValue> = rows
            .into_iter()
            .map(|row| JsValue::from(row.into_iter().map(javascript_value).collect::<Vec<_>>()))
            .collect();
        Ok(JsValue::from(rows))
    }

    /// Runs the waiting operations and gives the workbook as bytes, in the format it was opened
    /// from; `apply` first says what the operations did.
    ///
    /// # Errors
    ///
    /// `now` is no date of the workbook, or an operation fails, after which the workbook is gone.
    #[wasm_bindgen(js_name = toBytes)]
    pub fn run_into_bytes(&self, now: Option<f64>) -> Result<Vec<u8>, JsError> {
        let mut session = self.session.borrow_mut();
        let clock = moment(&session, now)?;
        let (_, bytes) = session.written(clock).map_err(failure)?;
        Ok(bytes)
    }
}

/// The place of a sheet that `position` gives.
fn place(position: f64) -> Result<usize, JsError> {
    // A sheet position is far below the largest integer that both types hold exactly.
    format!("{position}")
        .parse()
        .map_err(|_| JsError::new("a position is a whole number from zero"))
}

/// The moment that was given, which `null` is not.
fn moment(session: &Session, now: Option<f64>) -> Result<Clock, JsError> {
    now.ok_or(sheetrs_book::Error::Moment)
        .and_then(|milliseconds| session.clock_at(milliseconds))
        .map_err(failure)
}

fn javascript_value(value: Value) -> JsValue {
    match value {
        Value::Empty => JsValue::NULL,
        Value::Number(number) => JsValue::from_f64(number),
        Value::Bool(flag) => JsValue::from_bool(flag),
        Value::Text(text) => JsValue::from_str(&text),
        Value::Error(code) => JsValue::from(CellError { code }),
    }
}
