//! The settings of a document that change what its formulas give: how texts are compared, what a
//! criterion matches, iteration and precision. They are layered: an explicit parameter wins over
//! the settings the document carries, which win over the defaults of the system that read it.

use crate::Locale;

/// How the text of a criterion or of a search pattern is read.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum SearchMode {
    /// `*`, `?` and `~` stand for what they do in a spreadsheet.
    #[default]
    Wildcards,
    /// A regular expression.
    Regex,
    /// The text as it is.
    Literal,
}

/// The iteration of formulas that read themselves.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct Iteration {
    /// Whether a formula that reads itself is iterated instead of being `Err:522`.
    pub enabled: bool,
    /// The most steps.
    pub steps: u32,
    /// The change between two steps under which the iteration stops.
    pub minimum_change: f64,
}

/// The settings of a document that the calculation reads.
#[derive(Debug, Clone, PartialEq)]
pub struct Settings {
    /// Whether the comparison operators tell `a` from `A`.
    pub case_sensitive: bool,
    /// Whether `=` and `<>` in a criterion and in a lookup match the whole cell.
    pub whole_cell: bool,
    /// How criteria, lookups and `SEARCH` read their text.
    pub search: SearchMode,
    /// Whether a cell holds the number as its format shows it.
    pub precision_as_shown: bool,
    /// The iteration of circular formulas.
    pub iteration: Iteration,
    /// The locale the document says it is in, when its file says one.
    pub locale: Option<Locale>,
    /// Settings the file holds that no calculation reads, by name as the file spells them with
    /// the part as a prefix (`calcPr@calcMode`, `calculation-settings@null-year`), kept to write
    /// them back.
    pub opaque: Vec<(String, String)>,
}

impl Default for Settings {
    /// The settings of a new document of `LibreOffice`.
    fn default() -> Self {
        Self {
            case_sensitive: true,
            whole_cell: true,
            search: SearchMode::Wildcards,
            precision_as_shown: false,
            iteration: Iteration {
                enabled: false,
                steps: 100,
                minimum_change: 0.001,
            },
            locale: None,
            opaque: Vec::new(),
        }
    }
}

impl Settings {
    /// The settings of a document of ODS whose `table:calculation-settings` says nothing: the
    /// patterns are regular expressions, which is what the format meant before wildcards.
    #[must_use]
    pub fn ods_absent() -> Self {
        Self {
            search: SearchMode::Regex,
            ..Self::default()
        }
    }

    /// The settings of a document of XLSX that has no `calcPr`: texts are compared without regard
    /// to case, as the format does.
    #[must_use]
    pub fn xlsx_absent() -> Self {
        Self {
            case_sensitive: false,
            ..Self::default()
        }
    }

    /// The value of an opaque setting.
    #[must_use]
    pub fn opaque_value(&self, key: &str) -> Option<&str> {
        self.opaque
            .iter()
            .find(|(name, _)| name == key)
            .map(|(_, value)| value.as_str())
    }

    /// Keeps an opaque setting, replacing the one of the same key.
    pub fn set_opaque(&mut self, key: &str, value: &str) {
        match self.opaque.iter_mut().find(|(name, _)| name == key) {
            Some(entry) => value.clone_into(&mut entry.1),
            None => self.opaque.push((key.to_owned(), value.to_owned())),
        }
    }

    /// These settings with the parameters of `overrides` on top.
    #[must_use]
    pub fn layered(&self, overrides: &Overrides) -> Self {
        let mut settings = self.clone();
        if let Some(value) = overrides.case_sensitive {
            settings.case_sensitive = value;
        }
        if let Some(value) = overrides.whole_cell {
            settings.whole_cell = value;
        }
        if let Some(value) = overrides.search {
            settings.search = value;
        }
        if let Some(value) = overrides.precision_as_shown {
            settings.precision_as_shown = value;
        }
        if let Some(value) = overrides.iteration_enabled {
            settings.iteration.enabled = value;
        }
        if let Some(value) = overrides.iteration_steps {
            settings.iteration.steps = value;
        }
        if let Some(value) = overrides.iteration_minimum_change {
            settings.iteration.minimum_change = value;
        }
        settings
    }
}

/// The explicit parameters of a calculation, which win over the document. Each one that is not
/// set leaves the document's setting as it is.
#[derive(Debug, Clone, PartialEq, Default)]
pub struct Overrides {
    /// The locale of the calculation.
    pub locale: Option<Locale>,
    /// See [`Settings::case_sensitive`].
    pub case_sensitive: Option<bool>,
    /// See [`Settings::whole_cell`].
    pub whole_cell: Option<bool>,
    /// See [`Settings::search`].
    pub search: Option<SearchMode>,
    /// See [`Settings::precision_as_shown`].
    pub precision_as_shown: Option<bool>,
    /// See [`Iteration::enabled`].
    pub iteration_enabled: Option<bool>,
    /// See [`Iteration::steps`].
    pub iteration_steps: Option<u32>,
    /// See [`Iteration::minimum_change`].
    pub iteration_minimum_change: Option<f64>,
}

/// What the volatile functions read from outside the document, so that a result can be
/// reproduced. With none of it set the functions read the system, as `LibreOffice` does
/// (`replicate`); with a value set they give it (`injected`).
#[derive(Debug, Clone, PartialEq, Eq, Default)]
pub struct Environment {
    /// The seed of the generator of `RAND`, `RANDBETWEEN` and `RANDARRAY`: with it the numbers
    /// depend on the seed, the sheet and the cell, and on nothing else.
    pub seed: Option<u64>,
    /// The `system` of `INFO`.
    pub system: Option<String>,
    /// The `osversion` of `INFO`.
    pub os_version: Option<String>,
    /// The `release` of `INFO`.
    pub release: Option<String>,
    /// The `directory` of `INFO`.
    pub directory: Option<String>,
    /// The location of the document that `CELL("filename")` gives, as a URL.
    pub document_url: Option<String>,
}
