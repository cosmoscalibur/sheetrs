//! `new Search(text)`: the search of the dialog of `LibreOffice`, with the options that differ from
//! its defaults added one call each.

use sheetrs_ops::{Matching, SearchIn, Syntax};
use wasm_bindgen::prelude::*;

#[wasm_bindgen]
#[derive(Clone)]
pub struct Search {
    options: sheetrs_ops::Search,
    /// What `inFormulas` or `inValues` asked for; without either, each operation has its own.
    look_in: Option<SearchIn>,
}

impl Search {
    /// The search of an operation that looks in `look_in` unless asked.
    pub(crate) fn options(&self, look_in: SearchIn) -> sheetrs_ops::Search {
        let mut options = self.options.clone();
        options.look_in = self.look_in.unwrap_or(look_in);
        options
    }

    fn with(&self, change: impl FnOnce(&mut sheetrs_ops::Search)) -> Self {
        let mut options = self.options.clone();
        change(&mut options);
        Self {
            options,
            look_in: self.look_in,
        }
    }

    fn looking_in(&self, look_in: SearchIn) -> Self {
        Self {
            options: self.options.clone(),
            look_in: Some(look_in),
        }
    }
}

#[wasm_bindgen]
impl Search {
    #[wasm_bindgen(constructor)]
    #[must_use]
    pub fn new(text: &str) -> Search {
        Self {
            options: sheetrs_ops::Search::containing(text),
            look_in: None,
        }
    }

    #[wasm_bindgen(js_name = matchCase)]
    #[must_use]
    pub fn match_case(&self) -> Search {
        self.with(|options| options.case_sensitive = true)
    }

    #[wasm_bindgen(js_name = entireCells)]
    #[must_use]
    pub fn entire_cells(&self) -> Search {
        self.with(|options| options.matching = Matching::Whole)
    }

    /// Reads the text as a regular expression, in place of `wildcards`.
    #[must_use]
    pub fn regex(&self) -> Search {
        self.with(|options| options.syntax = Syntax::Regex)
    }

    /// Reads the text with wildcards, in place of `regex`.
    #[must_use]
    pub fn wildcards(&self) -> Search {
        self.with(|options| options.syntax = Syntax::Wildcards)
    }

    #[wasm_bindgen(js_name = byRow)]
    #[must_use]
    pub fn by_row(&self) -> Search {
        self.with(|options| options.by_row = true)
    }

    #[wasm_bindgen(js_name = filteredRows)]
    #[must_use]
    pub fn filtered_rows(&self) -> Search {
        self.with(|options| options.filtered_rows = true)
    }

    /// Searches the text of the formulas, which `replace` does unless asked.
    #[wasm_bindgen(js_name = inFormulas)]
    #[must_use]
    pub fn in_formulas(&self) -> Search {
        self.looking_in(SearchIn::Formulas)
    }

    /// Searches what the cells show, which `find` does unless asked.
    #[wasm_bindgen(js_name = inValues)]
    #[must_use]
    pub fn in_values(&self) -> Search {
        self.looking_in(SearchIn::Values)
    }
}
