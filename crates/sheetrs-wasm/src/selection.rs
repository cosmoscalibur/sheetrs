//! `book.select(address)`: the cells, lines or name that the next operation acts on.

use sheetrs_ops::{Notes, SearchIn};
use wasm_bindgen::prelude::*;

use crate::{Book, Search, failure};

/// A narrowing of the selection, applied before the operation.
#[derive(Clone)]
enum Narrowing {
    Offset(i32, i32),
    Used,
    Find(Search),
}

#[wasm_bindgen]
pub struct Selection {
    book: Book,
    address: String,
    narrowings: Vec<Narrowing>,
}

impl Selection {
    pub(crate) fn new(book: Book, address: &str) -> Result<Self, JsError> {
        sheetrs_ops::parse_address(address).map_err(failure)?;
        Ok(Self {
            book,
            address: address.to_owned(),
            narrowings: Vec::new(),
        })
    }

    /// The book with the operation that `act` makes on the selection.
    fn run(
        &self,
        act: impl FnOnce(sheetrs_ops::Selection) -> sheetrs_ops::Book,
    ) -> Result<Book, JsError> {
        self.book.plan(|plan| {
            let mut selection = plan.select(self.address.as_str());
            for narrowing in &self.narrowings {
                selection = match narrowing {
                    Narrowing::Offset(rows, columns) => {
                        selection.offset(i64::from(*rows), i64::from(*columns))
                    }
                    Narrowing::Used => selection.used(),
                    Narrowing::Find(search) => selection.find(search.options(SearchIn::Values)),
                };
            }
            act(selection)
        })
    }

    fn narrowed(&self, narrowing: Narrowing) -> Self {
        let mut narrowings = self.narrowings.clone();
        narrowings.push(narrowing);
        Self {
            book: self.book.handle(),
            address: self.address.clone(),
            narrowings,
        }
    }
}

#[wasm_bindgen]
impl Selection {
    /// The selection moved `rows` down and `columns` to the right.
    #[must_use]
    pub fn offset(&self, rows: i32, columns: i32) -> Selection {
        self.narrowed(Narrowing::Offset(rows, columns))
    }

    /// The used range of the sheet of the selection.
    #[must_use]
    pub fn used(&self) -> Selection {
        self.narrowed(Narrowing::Used)
    }

    /// The cells of the selection that `search` finds.
    #[must_use]
    pub fn find(&self, search: &Search) -> Selection {
        self.narrowed(Narrowing::Find(search.clone()))
    }

    /// Replaces what `search` finds in the selection by `replacement`.
    ///
    /// # Errors
    ///
    /// A run of operations failed before.
    pub fn replace(&self, search: &Search, replacement: &str) -> Result<Book, JsError> {
        self.run(|selection| selection.replace(search.options(SearchIn::Formulas), replacement))
    }

    /// Replaces the formulas of the selection by their values.
    ///
    /// # Errors
    ///
    /// A run of operations failed before.
    #[wasm_bindgen(js_name = toValues)]
    pub fn run_to_values(&self) -> Result<Book, JsError> {
        self.run(sheetrs_ops::Selection::to_values)
    }

    /// Deletes the lines or the name that is selected.
    ///
    /// # Errors
    ///
    /// A run of operations failed before.
    pub fn delete(&self) -> Result<Book, JsError> {
        self.run(sheetrs_ops::Selection::delete)
    }

    /// Inserts as many empty lines as are selected, before them.
    ///
    /// # Errors
    ///
    /// A run of operations failed before.
    pub fn insert(&self) -> Result<Book, JsError> {
        self.run(sheetrs_ops::Selection::insert)
    }

    /// Hides the lines that are selected.
    ///
    /// # Errors
    ///
    /// A run of operations failed before.
    pub fn hide(&self) -> Result<Book, JsError> {
        self.run(sheetrs_ops::Selection::hide)
    }

    /// Shows the lines that are selected.
    ///
    /// # Errors
    ///
    /// A run of operations failed before.
    pub fn show(&self) -> Result<Book, JsError> {
        self.run(sheetrs_ops::Selection::show)
    }

    /// Empties the contents of the selection, keeping its formats, and its notes unless
    /// `keepNotes` is `false`.
    ///
    /// # Errors
    ///
    /// A run of operations failed before.
    #[wasm_bindgen]
    pub fn clear(&self, keep_notes: Option<bool>) -> Result<Book, JsError> {
        let notes = if keep_notes.unwrap_or(true) {
            Notes::Keep
        } else {
            Notes::Delete
        };
        self.run(|selection| selection.clear(notes))
    }

    /// Copies the selection, for a `paste` later.
    ///
    /// # Errors
    ///
    /// A run of operations failed before.
    pub fn copy(&self) -> Result<Book, JsError> {
        self.run(sheetrs_ops::Selection::copy)
    }

    /// Cuts the selection, for a `paste` later.
    ///
    /// # Errors
    ///
    /// A run of operations failed before.
    pub fn cut(&self) -> Result<Book, JsError> {
        self.run(sheetrs_ops::Selection::cut)
    }

    /// Pastes what was copied or cut at the selection.
    ///
    /// # Errors
    ///
    /// A run of operations failed before.
    pub fn paste(&self) -> Result<Book, JsError> {
        self.run(sheetrs_ops::Selection::paste)
    }
}
