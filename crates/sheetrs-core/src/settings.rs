//! The settings of a document that the calculation reads: how texts are compared, what a criterion
//! matches and the iteration of circular formulas. The precision as shown rounds what a cell holds to the places it shows
//! (see `docs/specs/model/settings.md`). They are layered: an explicit parameter wins over the
//! settings the document carries, which win over the defaults of the system that read it.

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

/// The iteration of formulas that read themselves. Two iterations are equal when their minimum
/// changes have the same bits, so an undefined minimum equals itself.
#[derive(Debug, Clone, Copy)]
pub struct Iteration {
    /// Whether a formula that reads itself is iterated instead of being `Err:522`.
    pub enabled: bool,
    /// The most steps. `LibreOffice` keeps it in sixteen bits, so a larger count wraps around
    /// when it is read from a file or set (`steps_from_text`), and the calculation of a loop is
    /// bounded by [`Iteration::MOST_STEPS`] rounds.
    pub steps: u16,
    /// The change between two steps under which the iteration stops.
    pub minimum_change: f64,
}

impl PartialEq for Iteration {
    fn eq(&self, other: &Self) -> bool {
        self.enabled == other.enabled
            && self.steps == other.steps
            && self.minimum_change.to_bits() == other.minimum_change.to_bits()
    }
}

impl Eq for Iteration {}

impl Iteration {
    /// The largest number of steps.
    pub const MOST_STEPS: u16 = u16::MAX;

    /// The steps that `LibreOffice` reads from the text of a file: leading spaces, an optional sign
    /// and the digits that come first, which are 0 when there are none or when the number does not
    /// fit in 32 bits with its sign; the number is then kept modulo 65 536.
    #[must_use]
    pub fn steps_from_text(text: &str) -> u16 {
        let text = text.trim_start();
        let (negative, rest) = match text.strip_prefix('-') {
            Some(rest) => (true, rest),
            None => (false, text.strip_prefix('+').unwrap_or(text)),
        };
        let mut magnitude: i64 = 0;
        for digit in rest.chars().map_while(|character| character.to_digit(10)) {
            magnitude = magnitude * 10 + i64::from(digit);
            if magnitude > i64::from(i32::MAX) + 1 {
                return 0;
            }
        }
        let value = if negative { -magnitude } else { magnitude };
        if i32::try_from(value).is_err() {
            return 0;
        }
        u16::try_from(value.rem_euclid(65_536)).unwrap_or(0)
    }

    /// The minimum change that `LibreOffice` reads from the text of a file: leading spaces, an
    /// optional sign and the longest number that comes first (digits, a point and an exponent),
    /// `INF` and `NaN` without a sign for the infinite and the undefined, and 0 for anything else.
    /// A number out of range is infinite or 0. A negative or undefined minimum is never reached, so
    /// the loop runs every step.
    #[must_use]
    pub fn change_from_text(text: &str) -> f64 {
        let text = text.trim_start();
        if text.starts_with("NaN") {
            return f64::NAN;
        }
        let (negative, rest) = match text.strip_prefix('-') {
            Some(rest) => (true, rest),
            None => (false, text.strip_prefix('+').unwrap_or(text)),
        };
        let magnitude = if rest.starts_with("INF") {
            f64::INFINITY
        } else {
            Self::number_prefix(rest)
        };
        if negative { -magnitude } else { magnitude }
    }

    /// The minimum change as a file spells it, which [`Iteration::change_from_text`] reads back:
    /// `INF`, `-INF` and `NaN` for what is not a finite number.
    #[must_use]
    pub fn change_to_text(change: f64) -> String {
        if change.is_nan() {
            "NaN".to_owned()
        } else if change.is_infinite() {
            if change > 0.0 { "INF" } else { "-INF" }.to_owned()
        } else {
            change.to_string()
        }
    }

    fn number_prefix(text: &str) -> f64 {
        let bytes = text.as_bytes();
        let digits = |from: usize| {
            bytes.get(from..).map_or(0, |tail| {
                tail.iter().take_while(|byte| byte.is_ascii_digit()).count()
            })
        };
        let whole = digits(0);
        let mut end = whole;
        let mut fraction = 0;
        if bytes.get(end) == Some(&b'.') {
            fraction = digits(end + 1);
            end += 1 + fraction;
        }
        if whole + fraction == 0 {
            return 0.0;
        }
        let mantissa = text.get(..end).unwrap_or_default();
        let mut exponent = "";
        if matches!(bytes.get(end), Some(b'e' | b'E')) {
            let sign = usize::from(matches!(bytes.get(end + 1), Some(b'+' | b'-')));
            let count = digits(end + 1 + sign);
            if count > 0 {
                exponent = text
                    .get(end + 1..end + 1 + sign + count)
                    .unwrap_or_default();
            }
        }
        if exponent.is_empty() {
            mantissa.parse().unwrap_or(0.0)
        } else {
            format!("{mantissa}e{exponent}").parse().unwrap_or(0.0)
        }
    }
}

/// When the office calculates the formulas of a document again.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default)]
pub enum CalculationMode {
    /// After every change.
    #[default]
    Automatic,
    /// After every change, except the data tables, which XLSX can say and `LibreOffice` calculates
    /// as [`CalculationMode::Automatic`].
    AutomaticExceptTables,
    /// Only when the user asks.
    Manual,
}

/// When the office updates the values that a document caches from the documents it links to; the
/// modes of `LinkUpdateMode` of `LibreOffice`.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default)]
pub enum LinkUpdate {
    /// Never.
    Never,
    /// When the user agrees on load.
    OnRequest,
    /// On load, without asking.
    Always,
    /// As the settings of the office say.
    #[default]
    Global,
}

/// Whether a name that is not defined is looked up among the labels of the rows and columns.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default)]
pub enum LabelLookup {
    /// A name that is the text of a cell is the cells next to it.
    #[default]
    Automatic,
    /// A name that is not defined is `#NAME?`.
    Off,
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
    /// Whether a name that is not defined is read as the label of a row or a column that holds it as text.
    pub label_lookup: LabelLookup,
    /// The iteration of circular formulas.
    pub iteration: Iteration,
    /// Whether a formula reads the text that a cell holds as a constant with its line feeds and carriage returns.
    /// The office drops them for every document of XLSX and for an ODS whose default style of cells wraps text
    /// (the one it writes), and keeps them for an ODS whose default style says nothing of wrapping or that has
    /// no `styles.xml`.
    pub cell_line_breaks: CellLineBreaks,
    /// The language of the text of the document, when its file says one (`fo:language` and
    /// `fo:country` of the default style of an ODS). It is written back and the calculation never
    /// reads it: the office does not (see `docs/specs/model/l10n-office.md`).
    pub locale: Option<Locale>,
    /// When the office calculates the document again; the engine calculates when it is asked to,
    /// whatever this says.
    pub calculation: CalculationMode,
    /// When the office updates the values of the links to other documents, which the engine never
    /// opens.
    pub link_update: LinkUpdate,
    /// Settings the file holds that no calculation reads, by name as the file spells them with
    /// the part as a prefix (`calcPr@calcId`, `calculation-settings@null-year`), kept to write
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
            label_lookup: LabelLookup::Automatic,
            iteration: Iteration {
                enabled: false,
                steps: 100,
                minimum_change: 0.001,
            },
            cell_line_breaks: CellLineBreaks::Dropped,
            locale: None,
            calculation: CalculationMode::Automatic,
            link_update: LinkUpdate::Global,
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
            label_lookup: LabelLookup::Off,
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
        if let Some(value) = overrides.label_lookup {
            settings.label_lookup = value;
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
    /// See [`Settings::label_lookup`].
    pub label_lookup: Option<LabelLookup>,
    /// See [`Iteration::enabled`].
    pub iteration_enabled: Option<bool>,
    /// See [`Iteration::steps`].
    pub iteration_steps: Option<u16>,
    /// See [`Iteration::minimum_change`].
    pub iteration_minimum_change: Option<f64>,
}

/// What a formula reads of the line feeds and carriage returns of the text that a cell holds as a constant.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default)]
pub enum CellLineBreaks {
    /// The text without them.
    #[default]
    Dropped,
    /// The text as the cell holds it.
    Kept,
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
