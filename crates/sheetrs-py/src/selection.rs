//! `Book.select(address)`: the cells, lines, sheet or name that the next operation acts on.

use pyo3::exceptions::{PyTypeError, PyValueError};
use pyo3::prelude::*;
use pyo3::types::PyDict;
use sheetrs_ops::{Matching, Notes, Search, SearchIn, Syntax};

use crate::Book;

/// A narrowing of the selection, applied before the operation.
#[derive(Clone)]
enum Narrowing {
    Offset(i64, i64),
    Used,
    Find(Search),
}

#[pyclass(module = "sheetrs")]
pub(crate) struct Selection {
    book: Py<Book>,
    address: String,
    narrowings: Vec<Narrowing>,
}

impl Selection {
    pub(crate) fn new(book: Py<Book>, address: &str) -> Self {
        Self {
            book,
            address: address.to_owned(),
            narrowings: Vec::new(),
        }
    }

    /// The book with the operation that `act` makes on the selection.
    fn run(
        &self,
        py: Python<'_>,
        act: impl FnOnce(sheetrs_ops::Selection) -> sheetrs_ops::Book,
    ) -> PyResult<Py<Book>> {
        self.book.borrow_mut(py).plan(|plan| {
            let mut selection = plan.select(self.address.as_str());
            for narrowing in &self.narrowings {
                selection = match narrowing {
                    Narrowing::Offset(rows, columns) => selection.offset(*rows, *columns),
                    Narrowing::Used => selection.used(),
                    Narrowing::Find(search) => selection.find(search.clone()),
                };
            }
            act(selection)
        })?;
        Ok(self.book.clone_ref(py))
    }

    fn narrowed(&self, py: Python<'_>, narrowing: Narrowing) -> Self {
        let mut narrowings = self.narrowings.clone();
        narrowings.push(narrowing);
        Self {
            book: self.book.clone_ref(py),
            address: self.address.clone(),
            narrowings,
        }
    }
}

/// The search of the dialog of `LibreOffice` for `text`, with the keyword arguments that differ
/// from its defaults: `match_case`, `entire_cells`, `regex`, `wildcards`, `by_row`,
/// `filtered_rows` and `search_in`
/// (`"values"` or `"formulas"`, `look_in` by default).
fn search(text: &str, options: Option<&Bound<'_, PyDict>>, look_in: SearchIn) -> PyResult<Search> {
    let mut search = Search::containing(text);
    search.look_in = look_in;
    let Some(options) = options else {
        return Ok(search);
    };
    for (name, value) in options {
        match name.extract::<String>()?.as_str() {
            "match_case" => search.case_sensitive = value.extract()?,
            "entire_cells" => {
                if value.extract()? {
                    search.matching = Matching::Whole;
                }
            }
            "by_row" => search.by_row = value.extract()?,
            "filtered_rows" => search.filtered_rows = value.extract()?,
            "regex" => syntax(&mut search, value.extract()?, Syntax::Regex)?,
            "wildcards" => syntax(&mut search, value.extract()?, Syntax::Wildcards)?,
            "search_in" => {
                search.look_in = match value.extract::<String>()?.as_str() {
                    "values" => SearchIn::Values,
                    "formulas" => SearchIn::Formulas,
                    other => {
                        return Err(PyValueError::new_err(format!(
                            "{other} is not values or formulas"
                        )));
                    }
                };
            }
            other => {
                return Err(PyTypeError::new_err(format!(
                    "{other} is not an option of a search"
                )));
            }
        }
    }
    Ok(search)
}

/// Reads the text of `search` in `wanted` when `asked`.
fn syntax(search: &mut Search, asked: bool, wanted: Syntax) -> PyResult<()> {
    if !asked {
        return Ok(());
    }
    if search.syntax != Syntax::Text {
        return Err(PyValueError::new_err(
            "regex and wildcards exclude each other",
        ));
    }
    search.syntax = wanted;
    Ok(())
}

#[pymethods]
impl Selection {
    /// The selection moved `rows` down and `columns` to the right.
    fn offset(&self, py: Python<'_>, rows: i64, columns: i64) -> Self {
        self.narrowed(py, Narrowing::Offset(rows, columns))
    }

    /// The used range of the sheet of the selection.
    fn used(&self, py: Python<'_>) -> Self {
        self.narrowed(py, Narrowing::Used)
    }

    /// The cells of the selection that hold `text`, searched in the values unless said.
    #[pyo3(signature = (text, **options))]
    fn find(
        &self,
        py: Python<'_>,
        text: &str,
        options: Option<&Bound<'_, PyDict>>,
    ) -> PyResult<Self> {
        let search = search(text, options, SearchIn::Values)?;
        Ok(self.narrowed(py, Narrowing::Find(search)))
    }

    /// Replaces what `text` finds in the selection by `replacement`, searched in the formulas
    /// unless said.
    #[pyo3(signature = (text, replacement, **options))]
    fn replace(
        &self,
        py: Python<'_>,
        text: &str,
        replacement: &str,
        options: Option<&Bound<'_, PyDict>>,
    ) -> PyResult<Py<Book>> {
        let search = search(text, options, SearchIn::Formulas)?;
        self.run(py, |selection| selection.replace(search, replacement))
    }

    /// Replaces the formulas of the selection by their values.
    fn to_values(&self, py: Python<'_>) -> PyResult<Py<Book>> {
        self.run(py, sheetrs_ops::Selection::to_values)
    }

    /// Deletes the lines or the name that is selected.
    fn delete(&self, py: Python<'_>) -> PyResult<Py<Book>> {
        self.run(py, sheetrs_ops::Selection::delete)
    }

    /// Inserts as many empty lines as are selected, before them.
    fn insert(&self, py: Python<'_>) -> PyResult<Py<Book>> {
        self.run(py, sheetrs_ops::Selection::insert)
    }

    fn hide(&self, py: Python<'_>) -> PyResult<Py<Book>> {
        self.run(py, sheetrs_ops::Selection::hide)
    }

    fn show(&self, py: Python<'_>) -> PyResult<Py<Book>> {
        self.run(py, sheetrs_ops::Selection::show)
    }

    /// Empties the contents of the selection, keeping its formats.
    #[pyo3(signature = (*, keep_notes=true))]
    fn clear(&self, py: Python<'_>, keep_notes: bool) -> PyResult<Py<Book>> {
        let notes = if keep_notes {
            Notes::Keep
        } else {
            Notes::Delete
        };
        self.run(py, |selection| selection.clear(notes))
    }

    fn copy(&self, py: Python<'_>) -> PyResult<Py<Book>> {
        self.run(py, sheetrs_ops::Selection::copy)
    }

    fn cut(&self, py: Python<'_>) -> PyResult<Py<Book>> {
        self.run(py, sheetrs_ops::Selection::cut)
    }

    fn paste(&self, py: Python<'_>) -> PyResult<Py<Book>> {
        self.run(py, sheetrs_ops::Selection::paste)
    }
}
