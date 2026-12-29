//! Workbook model: sheets of cells, as read from and written to files.

use std::sync::Arc;
use std::sync::atomic::{AtomicU64, Ordering};

use crate::CellPos;
use crate::Locale;
use crate::cell_style::{CellProtection, CellStyle, Rgb};
use crate::opaque::OpaquePackage;
use crate::settings::{Environment, Overrides, Settings};
use crate::store::{
    Block, EditError, FormulaRef, LimitError, Line, Sheet, SheetBuilder, SheetView, Tables,
    ValueRef,
};

/// A spreadsheet error value, identified by the text a file stores for it.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum ErrorKind {
    /// `#NULL!`
    Null,
    /// `#DIV/0!`
    DivZero,
    /// `#VALUE!`
    Value,
    /// `#REF!`
    Ref,
    /// `#NAME?`
    Name,
    /// `#NUM!`
    Num,
    /// `#N/A`
    Na,
    /// Any other error text, kept as stored.
    Other(Arc<str>),
}

impl ErrorKind {
    /// Reads the error stored as `text`; text that is not a known error is kept in [`ErrorKind::Other`].
    #[must_use]
    pub fn from_text(text: &str) -> Self {
        match text {
            "#NULL!" => Self::Null,
            "#DIV/0!" => Self::DivZero,
            "#VALUE!" => Self::Value,
            "#REF!" => Self::Ref,
            "#NAME?" => Self::Name,
            "#NUM!" => Self::Num,
            "#N/A" => Self::Na,
            other => Self::Other(other.into()),
        }
    }

    /// The text files store for this error.
    #[must_use]
    pub fn as_text(&self) -> &str {
        match self {
            Self::Null => "#NULL!",
            Self::DivZero => "#DIV/0!",
            Self::Value => "#VALUE!",
            Self::Ref => "#REF!",
            Self::Name => "#NAME?",
            Self::Num => "#NUM!",
            Self::Na => "#N/A",
            Self::Other(text) => text,
        }
    }
}

/// The value of a cell: the constant it holds, or the cached result of its formula.
#[derive(Debug, Clone, PartialEq)]
pub enum Value {
    /// No value.
    Empty,
    /// A number; dates are numbers too.
    Number(f64),
    /// A boolean.
    Bool(bool),
    /// Text.
    Text(Arc<str>),
    /// An error value.
    Error(ErrorKind),
    /// The result of a formula that is a reference to an empty cell: it shows 0, is empty in
    /// comparisons and in the tests of a type, and is 0 in the rest. A workbook holds the 0.
    EmptyResult,
}

/// The formula of a cell.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum Formula {
    /// Formula text as the file stores it, in the grammar of its format.
    Text(String),
    /// A cell that reuses the formula of a shared group; the anchor cell is
    /// given by [`SheetView::shared_anchor`], which is `None` when the file does
    /// not contain the group's anchor.
    Shared {
        /// The group the cell belongs to.
        index: u32,
    },
}

/// One cell: its value and, when it holds a formula, the formula.
#[derive(Debug, Clone, PartialEq)]
pub struct Cell {
    /// The constant or cached result.
    pub value: Value,
    /// The formula, when the cell has one.
    pub formula: Option<Formula>,
    /// Whether `value` is a cache that `LibreOffice` does not trust on load and recalculates.
    pub stale: bool,
}

/// Whether a sheet is shown to the user.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Visibility {
    /// Shown.
    Visible,
    /// Hidden; the user can unhide it.
    Hidden,
    /// Hidden; the user cannot unhide it from the UI.
    VeryHidden,
}

/// How serial dates count: from 1899-12-30, from 1904-01-01 or from a date of the file.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default)]
pub enum DateSystem {
    /// Serial 0 is 1899-12-30.
    #[default]
    Date1900,
    /// Serial 0 is 1904-01-01.
    Date1904,
    /// Serial 0 is another date, which some formats let the file choose.
    Custom {
        /// Days from 1970-01-01 to the date of serial 0, negative before it.
        zero: i64,
    },
}

/// The grammar in which the formulas of a workbook are written, which is the one of the format it
/// was read from.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum FormulaGrammar {
    /// Office Open XML: the text of an `<f>` element, without `=`.
    #[default]
    Ooxml,
    /// `OpenFormula` as ODS writes it, with its namespace prefix and `=`.
    OpenFormula,
    /// The syntax `LibreOffice` itself uses, with `=`, as a text file holds it.
    Native,
}

/// A document that the formulas of a workbook refer to.
///
/// The value of such a reference is the one the file caches; it is never recalculated, because
/// the document is not opened.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct ExternalLink {
    /// Where the document is, as the file says: an address, or a path relative to the workbook.
    pub target: String,
}

/// What is known of the file a workbook was read from, apart from its content.
#[derive(Debug, Clone, Default, PartialEq)]
pub struct FileProperties {
    /// When the document was created, as its properties say: a serial number of the 1900 date
    /// system, in UTC when the text has an offset and as written otherwise.
    pub created: Option<f64>,
    /// The bytes of the file.
    pub size: Option<u64>,
    /// The extension of the name of the file, without the point, as the name has it; the readers
    /// of a stream do not know it, and whoever opens the file by its name sets it.
    pub extension: Option<String>,
}

/// What kind of code a [`MacroModule`] holds.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum MacroKind {
    /// A module of a Basic library, in the form that `LibreOffice` keeps it.
    Basic,
    /// A module of a VBA project.
    Vba,
}

/// A module of macro code that a workbook holds. The code is listed, never run.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct MacroModule {
    pub kind: MacroKind,
    /// The library or project the module is in.
    pub library: String,
    pub name: String,
}

/// The security warning that `LibreOffice` gives for a document that holds macros: the title and
/// the message of its macro warning, as its English strings have them.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct SecurityWarning {
    /// What the title says.
    pub title: &'static str,
    /// What the message says.
    pub message: &'static str,
}

/// The warning of a document with macros, which the model never runs.
pub const MACRO_WARNING: SecurityWarning = SecurityWarning {
    title: "Macros disabled",
    message: "Macros are disabled due to the Macro Security settings.",
};

/// A name that stands for an expression, such as a range, that formulas can use.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct NamedExpression {
    /// The name, which is unique within its scope without regard to case.
    pub name: String,
    /// The index of the sheet the name belongs to; `None` for a name of the workbook.
    pub scope: Option<usize>,
    /// The expression in the grammar of the workbook (see [`FormulaGrammar`]), without a
    /// leading `=` and without surrounding spaces.
    pub expression: String,
    /// Whether the name is kept out of the lists offered to the user.
    pub hidden: bool,
    /// The cell that the references of the expression that are not absolute are written from: the
    /// cell that uses the name reads them moved by its distance to this one.
    pub base: CellPos,
    /// The index of the sheet of the base cell: the references without sheet are read as those of
    /// that sheet, which the deletion of it turns into errors.
    pub base_sheet: usize,
}

/// What tells a workbook from every other one of the process, and from its clones.
#[derive(Debug)]
struct Identity(u64);

impl Default for Identity {
    fn default() -> Self {
        static NEXT: AtomicU64 = AtomicU64::new(0);
        Self(NEXT.fetch_add(1, Ordering::Relaxed))
    }
}

impl Clone for Identity {
    /// A clone is another workbook from the moment it exists.
    fn clone(&self) -> Self {
        Self::default()
    }
}

/// An ordered list of sheets, with the tables of strings and formulas they share.
#[derive(Debug, Clone, Default)]
pub struct Workbook {
    identity: Identity,
    pub(crate) sheets: Vec<Sheet>,
    /// The index of the sheet the workbook opens on.
    active: usize,
    pub(crate) tables: Tables,
    date_system: DateSystem,
    grammar: FormulaGrammar,
    external_links: Vec<ExternalLink>,
    /// The place in `external_links` of each target, to tell a repeated one at once.
    external_targets: std::collections::HashMap<String, usize>,
    /// The place in `external_links` of the document that each number of the formulas of XLSX
    /// names (`[1]`).
    external_numbers: std::collections::HashMap<usize, usize>,
    /// What the file keeps of the cells of the document of each number.
    external_caches: std::collections::BTreeMap<usize, crate::ExternalCache>,
    macro_modules: Vec<MacroModule>,
    /// The code of each module of `macro_modules`, by its place, when the reader read it.
    macro_code: Vec<Option<String>>,
    opaque: Option<OpaquePackage>,
    names: Vec<NamedExpression>,
    /// What the document says about its calculation.
    settings: Settings,
    /// The explicit parameters, which win over `settings`.
    overrides: Overrides,
    /// `settings` with `overrides` on top, which the calculation reads.
    effective: Settings,
    environment: Environment,
    /// The locale the calculation reads and shows values in: the explicit one, else `en_US`.
    locale: Arc<Locale>,
    /// The width in twips of the digit of the default font, when the document names the font.
    digit_twips: Option<f64>,
    /// The width in twips of the digit of the font of the default cell style, when it is not the
    /// default font.
    cell_style_digit_twips: Option<f64>,
    /// Why the package the workbook was read from is not carried with it, when it is not.
    uncarried: Option<String>,
    /// Why the default font of the document was not applied, when it was not.
    default_font_issue: Option<String>,
    /// The cell styles, by their number.
    cell_styles: Vec<CellStyle>,
    /// The number of the first style of `cell_styles` that equals each one.
    style_numbers: std::collections::HashMap<CellStyle, u32>,
    /// The number of each style that [`Workbook::derived_style`] has given, by its base and code.
    derived_numbers: std::collections::HashMap<(Option<u32>, Arc<str>), u32>,
    /// The base of each of those styles, by its number.
    style_bases: std::collections::HashMap<u32, Option<u32>>,
    /// The style of the cells that name none.
    default_cell_style: CellStyle,
    file: FileProperties,
}

impl Workbook {
    /// Sets the cell styles: `styles[style]` is the style of that number.
    pub fn set_cell_styles(&mut self, styles: Vec<CellStyle>) {
        self.style_numbers.clear();
        self.derived_numbers.clear();
        self.style_bases.clear();
        for (number, style) in styles.iter().enumerate().rev() {
            self.style_numbers
                .insert(style.clone(), u32::try_from(number).unwrap_or(0));
        }
        self.cell_styles = styles;
    }

    /// The number of the style `style`: the first style that equals it, or a new one. `General`
    /// with the default protection is the style 0, which a workbook has from the start.
    pub fn style_for(&mut self, style: CellStyle) -> u32 {
        if self.cell_styles.is_empty() {
            self.set_cell_styles(vec![CellStyle::default()]);
        }
        if let Some(&number) = self.style_numbers.get(&style) {
            return number;
        }
        let number = u32::try_from(self.cell_styles.len()).unwrap_or(0);
        self.style_numbers.insert(style.clone(), number);
        self.cell_styles.push(style);
        number
    }

    /// Adds `style` after the others, also when one of them equals it: the styles of a package can
    /// differ in what the model does not hold. Gives its number.
    pub fn add_cell_style(&mut self, style: CellStyle) -> u32 {
        let number = u32::try_from(self.cell_styles.len()).unwrap_or(0);
        self.style_numbers.entry(style.clone()).or_insert(number);
        self.cell_styles.push(style);
        number
    }

    /// The number of the style that is the one numbered `base`, or the default one for `None`,
    /// with the number format `code`. A style of a package holds more than the model does (font,
    /// alignment, borders), so two that the model cannot tell apart are not one: the writer of
    /// the package makes this one from that of `base`.
    pub fn derived_style(&mut self, base: Option<u32>, code: &str) -> u32 {
        if self.cell_styles.is_empty() {
            self.set_cell_styles(vec![CellStyle::default()]);
        }
        let base = base.and_then(|number| match self.style_bases.get(&number) {
            Some(&root) => root,
            None => Some(number),
        });
        let held = base
            .and_then(|number| self.cell_styles.get(number as usize))
            .unwrap_or(&self.default_cell_style);
        if let Some(number) = base
            && &*held.number_format == code
        {
            return number;
        }
        let mut style = held.clone();
        style.number_format = code.into();
        let key = (base, Arc::clone(&style.number_format));
        if let Some(&number) = self.derived_numbers.get(&key) {
            return number;
        }
        let number = u32::try_from(self.cell_styles.len()).unwrap_or(0);
        self.cell_styles.push(style);
        self.derived_numbers.insert(key, number);
        self.style_bases.insert(number, base);
        number
    }

    /// The base of the style `number` when [`Workbook::derived_style`] gave it.
    #[must_use]
    pub fn style_base(&self, number: u32) -> Option<Option<u32>> {
        self.style_bases.get(&number).copied()
    }

    /// Gives the cell at `pos` of the sheet at index `sheet` the style numbered `style`, whether
    /// it holds a value or not. Does nothing when the sheet is not there.
    pub fn set_cell_style(&mut self, sheet: usize, pos: CellPos, style: u32) {
        if let Some(found) = self.sheets.get_mut(sheet) {
            found.set_cell_style(pos, style);
        }
    }

    /// Whether the number format of the cell at `pos` of the sheet at index `sheet` is one that
    /// the result of its formula gave it (see [`Workbook::set_result_formats`]).
    #[must_use]
    pub fn has_result_format(&self, sheet: usize, pos: CellPos) -> bool {
        self.sheets
            .get(sheet)
            .is_some_and(|found| found.is_deduced_style(pos))
    }

    /// Gives each cell, by sheet and position, the number format `code` that the result of its
    /// formula has, or takes the one that an earlier result gave it. A cell with a format of its
    /// own keeps it.
    pub fn set_result_formats(
        &mut self,
        formats: impl IntoIterator<Item = ((usize, CellPos), Option<Arc<str>>)>,
    ) {
        let general: Arc<str> = "General".into();
        // The style that each style and code give, which most cells of a calculation share.
        let mut styles: std::collections::HashMap<(Option<u32>, Arc<str>), (bool, u32)> =
            std::collections::HashMap::new();
        for ((sheet, pos), code) in formats {
            let Some(view) = self.sheets().nth(sheet) else {
                continue;
            };
            let base = view.style_at(pos);
            let deduced = self.has_result_format(sheet, pos);
            let code = code.unwrap_or_else(|| Arc::clone(&general));
            let key = (base, Arc::clone(&code));
            let (own, style) = if let Some(found) = styles.get(&key) {
                *found
            } else {
                let own = self.cell_style_of(sheet, pos).number_format != general;
                let found = (own, self.derived_style(base, &code));
                styles.insert(key, found);
                found
            };
            if !deduced && own {
                continue;
            }
            if let Some(found) = self.sheets.get_mut(sheet) {
                if code == general {
                    found.set_cell_style(pos, style);
                } else {
                    found.set_deduced_style(pos, style);
                }
            }
        }
    }

    /// Gives the cell at `pos` of the sheet at index `sheet` the note `note`, or takes the one it
    /// has. Does nothing when the sheet is not there.
    pub fn set_note(&mut self, sheet: usize, pos: CellPos, note: Option<Arc<crate::CellNote>>) {
        if let Some(found) = self.sheets.get_mut(sheet) {
            found.set_note(pos, note);
        }
    }

    /// Adds a table to the sheet at index `sheet`. Does nothing when the sheet is not there.
    pub fn add_table(&mut self, sheet: usize, table: crate::Table) {
        if let Some(found) = self.sheets.get_mut(sheet) {
            found.add_table(table);
        }
    }

    /// Takes the table called `name` from the sheet at index `sheet`, if it has it.
    pub fn take_table(&mut self, sheet: usize, name: &str) -> Option<crate::Table> {
        self.sheets.get_mut(sheet)?.take_table(name)
    }

    /// Moves each note of the sheet at index `sheet` to the cell that `moved` gives for its cell,
    /// or takes it when it gives none.
    pub fn move_notes(&mut self, sheet: usize, moved: &dyn Fn(CellPos) -> Option<CellPos>) {
        if let Some(found) = self.sheets.get_mut(sheet) {
            found.move_notes(moved);
        }
    }

    /// The number of the style whose number format is `code`, as the office shows it, with the
    /// default protection (see [`Workbook::style_for`]).
    pub fn style_for_format(&mut self, code: &str) -> u32 {
        self.style_for(CellStyle::with_format(code))
    }

    /// The cell styles, in the order of their numbers.
    #[must_use]
    pub fn cell_styles(&self) -> &[CellStyle] {
        &self.cell_styles
    }

    /// The style of the cells that name none, nor do their row and column.
    #[must_use]
    pub fn default_cell_style(&self) -> &CellStyle {
        &self.default_cell_style
    }

    /// Sets the style of the cells that name none (see [`Workbook::default_cell_style`]).
    pub fn set_default_cell_style(&mut self, style: CellStyle) {
        self.default_cell_style = style;
    }

    /// The style of the cell at `pos` of the sheet `sheet`: the style of the cell, else that of its
    /// row, else that of its column, else [`Workbook::default_cell_style`].
    #[must_use]
    pub fn cell_style_of(&self, sheet: usize, pos: CellPos) -> &CellStyle {
        self.sheets()
            .nth(sheet)
            .and_then(|view| view.style_at(pos))
            .and_then(|style| self.cell_styles.get(usize::try_from(style).ok()?))
            .unwrap_or(&self.default_cell_style)
    }

    /// The code of the number format of the cell at `pos` of the sheet `sheet`, as the office
    /// shows it (see [`Workbook::cell_style_of`]).
    #[must_use]
    pub fn number_format_of(&self, sheet: usize, pos: CellPos) -> &str {
        &self.cell_style_of(sheet, pos).number_format
    }

    /// The protection of the cell at `pos` of the sheet `sheet` (see [`Workbook::cell_style_of`]).
    #[must_use]
    pub fn protection_of(&self, sheet: usize, pos: CellPos) -> CellProtection {
        self.cell_style_of(sheet, pos).protection
    }

    /// The color of the text of the cell at `pos` of the sheet `sheet` (see
    /// [`Workbook::cell_style_of`]); `None` for the automatic color.
    #[must_use]
    pub fn font_color_of(&self, sheet: usize, pos: CellPos) -> Option<Rgb> {
        self.cell_style_of(sheet, pos).font_color
    }

    /// The color of the background of the cell at `pos` of the sheet `sheet` (see
    /// [`Workbook::cell_style_of`]); `None` for a transparent background.
    #[must_use]
    pub fn background_of(&self, sheet: usize, pos: CellPos) -> Option<Rgb> {
        self.cell_style_of(sheet, pos).background
    }

    /// The width in twips of the digit of the default font of the document, by which the width in
    /// characters of an XLSX column becomes a size (see [`Size::in_points_with`](crate::Size::in_points_with)).
    /// It is that of Arial 10 and Calibri 11 until [`Workbook::set_default_font`] says otherwise.
    #[must_use]
    pub fn digit_twips(&self) -> f64 {
        self.digit_twips.unwrap_or(crate::digit::DEFAULT_TWIPS)
    }

    /// Why the package that the workbook was read from could not be carried with it (its opaque
    /// content), when the reader says so: the writer of that format cannot put back what it did
    /// not keep.
    #[must_use]
    pub fn uncarried(&self) -> Option<&str> {
        self.uncarried.as_deref()
    }

    /// Records why the package is not carried with the workbook.
    pub fn set_uncarried(&mut self, reason: &str) {
        self.uncarried = Some(reason.to_owned());
    }

    /// Sets the default font of the document, `font` at `points`, which fixes
    /// [`Workbook::digit_twips`]. A size that was not measured with the oracle leaves the digit as it
    /// was and is recorded in [`Workbook::default_font_issue`].
    pub fn set_default_font(&mut self, font: &str, points: f64) {
        match crate::digit::digit_twips(font, points) {
            Some(digit) => self.digit_twips = Some(digit),
            None => self.set_default_font_issue(&format!(
                "the digit of {font} at {points} points is not measured"
            )),
        }
    }

    /// Sets [`Workbook::digit_twips`] to `twips`, the digit of a default font already measured.
    pub fn set_digit_twips(&mut self, twips: f64) {
        self.digit_twips = Some(twips);
    }

    /// The width in twips of the digit of the font of the default cell style, by which
    /// `CELL("width")` divides the width of a column: [`Workbook::digit_twips`] unless
    /// [`Workbook::set_cell_style_digit_twips`] says otherwise.
    #[must_use]
    pub fn cell_style_digit_twips(&self) -> f64 {
        self.cell_style_digit_twips
            .unwrap_or_else(|| self.digit_twips())
    }

    /// Sets [`Workbook::cell_style_digit_twips`] to `twips`, the digit of a font already measured.
    pub fn set_cell_style_digit_twips(&mut self, twips: f64) {
        self.cell_style_digit_twips = Some(twips);
    }

    /// Why the default font of the document was not applied to the sizes of the columns, when it was
    /// not: its size was not measured, or the part that names it could not be read. The sizes then
    /// count with the digit of Arial 10 and Calibri 11.
    #[must_use]
    pub fn default_font_issue(&self) -> Option<&str> {
        self.default_font_issue.as_deref()
    }

    /// Whether a column of some sheet has a size in digits of the default font (`characters`) or in
    /// points: the sizes that a writer converts to the other unit with [`Workbook::digit_twips`].
    #[must_use]
    pub fn has_column_sizes(&self, characters: bool) -> bool {
        self.sheets().any(|sheet| {
            sheet.column_attrs().any(|(_, _, attrs)| {
                matches!(
                    (attrs.size, characters),
                    (Some(crate::Size::Characters(_)), true)
                        | (Some(crate::Size::Points(_)), false)
                )
            })
        })
    }

    /// Records why the default font was not applied.
    pub fn set_default_font_issue(&mut self, reason: &str) {
        self.default_font_issue = Some(reason.to_owned());
    }

    /// The settings the calculation reads: those of the document with the explicit parameters on
    /// top.
    #[must_use]
    pub fn config(&self) -> &Settings {
        &self.effective
    }

    /// The settings the document carries, as its file said them.
    #[must_use]
    pub fn settings(&self) -> &Settings {
        &self.settings
    }

    /// Replaces the settings of the document.
    pub fn set_settings(&mut self, settings: Settings) {
        self.settings = settings;
        self.layer();
    }

    /// Computes what the calculation reads from the document and the parameters.
    fn layer(&mut self) {
        self.effective = self.settings.layered(&self.overrides);
        let chosen = self.overrides.locale.clone().unwrap_or_default();
        if *self.locale != chosen {
            self.locale = Arc::new(chosen);
        }
    }

    /// The locale of the language of the document (`Settings::locale`), else `en_US`: what the
    /// writers of a package take the words and the separators of the file from.
    #[must_use]
    pub fn document_locale(&self) -> Locale {
        self.settings.locale.clone().unwrap_or_default()
    }

    /// The locale the calculation reads and shows values in: the one of the parameters, else
    /// `en_US`, the locale of an office whose system locale is not set. The locale a file names
    /// for the language of its text (`Settings::locale`) is not read by the calculation.
    #[must_use]
    pub fn locale(&self) -> &Arc<Locale> {
        &self.locale
    }

    /// The explicit parameters.
    #[must_use]
    pub fn overrides(&self) -> &Overrides {
        &self.overrides
    }

    /// Replaces the explicit parameters, which are not part of the document and are not written.
    pub fn set_overrides(&mut self, overrides: Overrides) {
        self.overrides = overrides;
        self.layer();
    }

    /// What the volatile functions read from outside the document.
    #[must_use]
    pub fn environment(&self) -> &Environment {
        &self.environment
    }

    /// Replaces what the volatile functions read from outside the document; it is not written.
    pub fn set_environment(&mut self, environment: Environment) {
        self.environment = environment;
    }

    /// Creates a workbook without sheets.
    #[must_use]
    pub fn new() -> Self {
        Self::default()
    }

    /// The sheets, in workbook order.
    pub fn sheets(&self) -> impl ExactSizeIterator<Item = SheetView<'_>> {
        self.sheets
            .iter()
            .map(|sheet| SheetView::new(&self.tables, sheet))
    }

    /// The sheet that the office finds under `name`: the first one whose name is the same as
    /// `name` for [`is_same_name`](crate::is_same_name), which ignores case.
    #[must_use]
    pub fn sheet(&self, name: &str) -> Option<SheetView<'_>> {
        self.find_sheet_position(name)
            .and_then(|index| self.sheets().nth(index))
    }

    /// The place of the sheet that the office finds under `name` (see [`Workbook::sheet`]).
    #[must_use]
    pub fn find_sheet_position(&self, name: &str) -> Option<usize> {
        self.sheets
            .iter()
            .position(|sheet| crate::is_same_name(sheet.name(), name))
    }

    /// The index of the sheet the workbook opens on, which the office shows whatever its
    /// visibility says; 0 in a workbook without sheets.
    #[must_use]
    pub fn active_sheet(&self) -> usize {
        self.active
    }

    /// Makes the sheet at index `sheet` the one the workbook opens on, and shows it.
    ///
    /// # Errors
    ///
    /// [`EditError`] when there is no sheet at `sheet`.
    pub fn set_active_sheet(&mut self, sheet: usize) -> Result<(), EditError> {
        self.sheets
            .get_mut(sheet)
            .ok_or(EditError::NoSheet)?
            .set_visibility(Visibility::Visible);
        self.active = sheet;
        Ok(())
    }

    /// The sheet the office shows in place of the one at `sheet` when that one stops being shown
    /// or is removed: the first shown sheet from `sheet` on, or the last shown one before it, or
    /// the sheet at `sheet` (the last one when `sheet` is beyond it) when none is shown.
    fn shown_from(&self, sheet: usize) -> usize {
        let shown = |index: &usize| self.sheets[*index].visibility() == Visibility::Visible;
        (sheet..self.sheets.len())
            .find(shown)
            .or_else(|| (0..sheet.min(self.sheets.len())).rev().find(shown))
            .unwrap_or_else(|| sheet.min(self.sheets.len().saturating_sub(1)))
    }

    /// Starts a sheet called `name`; it joins the workbook when the builder is finished.
    pub fn sheet_builder(&mut self, name: impl Into<String>) -> SheetBuilder<'_> {
        SheetBuilder::new(self, name.into())
    }

    /// Replaces the value of the cell at `pos` of the sheet at index `sheet`, which stops being
    /// stale. Returns `false` when there is no such cell.
    ///
    /// # Errors
    ///
    /// [`LimitError`] when the value does not fit the tables of the workbook.
    pub fn set_result(
        &mut self,
        sheet: usize,
        pos: CellPos,
        value: &Value,
    ) -> Result<bool, LimitError> {
        let borrowed = match value {
            Value::Empty => ValueRef::Empty,
            Value::Number(number) => ValueRef::Number(*number),
            Value::EmptyResult => ValueRef::Number(0.0),
            Value::Bool(flag) => ValueRef::Bool(*flag),
            Value::Text(text) => ValueRef::Text(text),
            Value::Error(kind) => ValueRef::Error(kind.clone()),
        };
        match self.sheets.get_mut(sheet) {
            Some(found) => found.set_result(&mut self.tables, pos, &borrowed),
            None => Ok(false),
        }
    }

    /// Freezes the dynamic arrays that start at `firsts` in the sheet at index `sheet` (see
    /// [`SheetView::frozen_spills`](crate::SheetView::frozen_spills)).
    pub fn freeze_spills(&mut self, sheet: usize, firsts: &[CellPos]) {
        if let Some(found) = self.sheets.get_mut(sheet) {
            found.freeze_spills(firsts);
        }
    }

    /// Makes the area of the array formula that starts at `first` in the sheet at index `sheet` end at
    /// `last`, as the spill of a dynamic array does when its result changes size: the cells that the
    /// area gains hold the formula of the array, and those that it loses, which still hold the text
    /// that filled them, are emptied. Returns `false` when no array starts at `first`.
    ///
    /// # Errors
    ///
    /// [`LimitError::ArrayCells`] when the area would hold more than [`max_array_cells`](crate::max_array_cells) cells.
    pub fn resize_array(
        &mut self,
        sheet: usize,
        first: CellPos,
        last: CellPos,
    ) -> Result<bool, LimitError> {
        let cells = (u64::from(last.row.saturating_sub(first.row)) + 1)
            * (u64::from(last.col.saturating_sub(first.col)) + 1);
        if cells > crate::max_array_cells() {
            return Err(LimitError::ArrayCells);
        }
        let Some(found) = self.sheets.get_mut(sheet) else {
            return Ok(false);
        };
        let columns = found.resize_array(&self.tables, first, last);
        if let Some((from, to)) = columns {
            found.seal_columns(from, to);
        }
        Ok(columns.is_some())
    }

    /// Like [`Workbook::resize_array`], and the cells that the area gains stay pending: [`Workbook::set_result`]
    /// writes them, and [`Workbook::seal`] has to run before the sheet is read, which costs once for all the
    /// areas that were resized and not once for each.
    ///
    /// # Errors
    ///
    /// [`LimitError::ArrayCells`] when the area would hold more than [`max_array_cells`](crate::max_array_cells) cells.
    pub fn resize_array_unsealed(
        &mut self,
        sheet: usize,
        first: CellPos,
        last: CellPos,
    ) -> Result<bool, LimitError> {
        let cells = (u64::from(last.row.saturating_sub(first.row)) + 1)
            * (u64::from(last.col.saturating_sub(first.col)) + 1);
        if cells > crate::max_array_cells() {
            return Err(LimitError::ArrayCells);
        }
        let Some(found) = self.sheets.get_mut(sheet) else {
            return Ok(false);
        };
        Ok(found.resize_array(&self.tables, first, last).is_some())
    }

    /// Merges into the sheets the cells that [`Workbook::resize_array_unsealed`] left pending.
    pub fn seal(&mut self) {
        for sheet in &mut self.sheets {
            sheet.seal();
        }
    }

    /// Gives the formula of the cell at `pos` of the sheet at index `sheet`, which has to hold a
    /// cell, the text `text`. Returns `false` when there is no such cell.
    ///
    /// # Errors
    ///
    /// [`EditError`] when the sheet is not there or the text does not fit the tables.
    pub fn set_formula_text(
        &mut self,
        sheet: usize,
        pos: CellPos,
        text: &str,
        stale: bool,
    ) -> Result<bool, EditError> {
        let found = self.sheets.get_mut(sheet).ok_or(EditError::NoSheet)?;
        Ok(found.set_formula_text(&mut self.tables, pos, text, stale)?)
    }

    /// Confirms that `texts` formulas of `bytes` bytes in all can be given their text with
    /// [`Workbook::set_formula_text`], without changing anything.
    ///
    /// # Errors
    ///
    /// [`EditError::Limit`] when they do not fit the tables.
    pub fn check_formula_room(&self, texts: usize, bytes: usize) -> Result<(), EditError> {
        Ok(self.tables.check_formula_room(texts, bytes)?)
    }

    /// Replaces everything inside the rectangle from `first` to `last` of the sheet at index
    /// `sheet` by `block`: the cells there are emptied, their styles and formatted texts and the
    /// array formulas inside it go, and the block is written. Nothing changes on an error.
    ///
    /// # Errors
    ///
    /// [`EditError`] when the sheet is not there, the rectangle holds the anchor of a shared group
    /// that has dependents outside it (see [`Workbook::write_block_resolving`]) or the block has a
    /// cell with a shared formula, the rectangle cuts an array formula, or the block does not fit
    /// the tables. Dependents of a shared group inside the rectangle are emptied like any cell.
    pub fn write_block(
        &mut self,
        sheet: usize,
        first: CellPos,
        last: CellPos,
        block: &Block,
    ) -> Result<(), EditError> {
        let found = self.sheets.get_mut(sheet).ok_or(EditError::NoSheet)?;
        found.write_block(&mut self.tables, first, last, block)
    }

    /// Gives the default cell style to the cells inside the rectangle from `first` to `last` of
    /// the sheet at index `sheet` that have no style of their own and whose row or column has
    /// one, as an edit that leaves a cell without a style does.
    ///
    /// # Errors
    ///
    /// [`EditError::NoSheet`] when the workbook has no sheet at `sheet`.
    pub fn cover_line_styles(
        &mut self,
        sheet: usize,
        first: CellPos,
        last: CellPos,
    ) -> Result<(), EditError> {
        if !self
            .sheets
            .get(sheet)
            .ok_or(EditError::NoSheet)?
            .has_line_styles()
        {
            return Ok(());
        }
        let default = self.style_for(self.default_cell_style().clone());
        self.sheets
            .get_mut(sheet)
            .ok_or(EditError::NoSheet)?
            .cover_line_styles(first, last, default);
        Ok(())
    }

    /// Like [`Workbook::write_block`], and when the rectangle holds the anchor of a shared
    /// formula group that has dependents outside it, those dependents are given the text that
    /// `resolve` returns from the sheet, the position of the cell and its formula (as in
    /// [`Workbook::unshare_formulas`]) before the block is written. A group that is not touched
    /// stays shared. The values of the cells outside the rectangle do not change, so an error of
    /// the write leaves the workbook as it was except for the groups that were written out.
    ///
    /// # Errors
    ///
    /// [`EditError`] as [`Workbook::write_block`], and [`EditError::SharedFormulas`] when
    /// `resolve` gives no text for a dependent.
    pub fn write_block_resolving<F>(
        &mut self,
        sheet: usize,
        first: CellPos,
        last: CellPos,
        block: &Block,
        mut resolve: F,
    ) -> Result<(), EditError>
    where
        F: FnMut(&SheetView<'_>, CellPos, FormulaRef<'_>) -> Option<String>,
    {
        let found = self.sheets.get_mut(sheet).ok_or(EditError::NoSheet)?;
        found.seal();
        let groups: Vec<u32> = found
            .anchors_in(first, last)
            .into_iter()
            .filter_map(|(group, left)| left.then_some(group))
            .collect();
        if !groups.is_empty() {
            let view = self.sheets().nth(sheet).ok_or(EditError::NoSheet)?;
            let inside = |pos: CellPos| {
                (first.row..=last.row).contains(&pos.row)
                    && (first.col..=last.col).contains(&pos.col)
            };
            let mut members = Vec::new();
            for (pos, cell) in view.cells_by_column() {
                let Some(formula @ FormulaRef::Shared { index }) = cell.formula else {
                    continue;
                };
                if inside(pos) || !groups.contains(&index) {
                    continue;
                }
                members.push((
                    pos,
                    resolve(&view, pos, formula).ok_or(EditError::SharedFormulas)?,
                ));
            }
            let bytes = members.iter().map(|(_, text)| text.len()).sum();
            self.check_formula_room(members.len(), bytes)?;
            for (pos, text) in members {
                self.set_formula_text(sheet, pos, &text, false)?;
            }
            self.sheets
                .get_mut(sheet)
                .ok_or(EditError::NoSheet)?
                .forget_groups(&groups);
        }
        self.write_block(sheet, first, last, block)
    }

    /// Turns the formula of the cell at `pos` of the sheet at index `sheet` into the value it
    /// caches. Returns `false` when there is no such cell.
    ///
    /// # Errors
    ///
    /// [`EditError`] when the sheet is not there.
    pub fn clear_formula(&mut self, sheet: usize, pos: CellPos) -> Result<bool, EditError> {
        Ok(self
            .sheets
            .get_mut(sheet)
            .ok_or(EditError::NoSheet)?
            .clear_formula(pos))
    }

    /// Adds an empty sheet called `name` at `position`; the sheets from there on follow it, and
    /// the sheet goes last when `position` is beyond the last. The names scoped to the sheets that
    /// follow keep their sheet.
    pub fn add_sheet(&mut self, name: &str, position: usize) {
        self.sheet_builder(name).finish();
        self.place_last_sheet(position);
    }

    /// Adds a copy of the sheet at index `from`, called `name`, at `position`; the sheets from
    /// there on follow it, and the copy goes last when `position` is beyond the last. The copy is
    /// shown, whether the sheet is or not, and has cells, formulas, shared and array formulas,
    /// styles and rows as the sheet has them, but no part of its own in a package. The names
    /// scoped to the sheets that follow keep their sheet; the copy has no names. Returns the index
    /// of the copy.
    ///
    /// # Errors
    ///
    /// [`EditError`] when there is no sheet at `from`.
    pub fn duplicate_sheet(
        &mut self,
        from: usize,
        name: &str,
        position: usize,
    ) -> Result<usize, EditError> {
        let mut copy = self
            .sheets
            .get(from)
            .ok_or(EditError::NoSheet)?
            .copy_as(name);
        self.rename_copied_tables(&mut copy);
        self.push_sheet(copy);
        Ok(self.place_last_sheet(position))
    }

    /// Gives each table of `copy` a name that no table of the workbook has, as `LibreOffice` names
    /// the copies, one after another in the order of their names: a name that ends in `_` and a
    /// number counts on from it, another one from `_2`.
    fn rename_copied_tables(&self, copy: &mut Sheet) {
        let tables = copy.named_tables_mut();
        if tables.is_empty() {
            return;
        }
        let mut taken: std::collections::HashSet<String> = self
            .sheets()
            .flat_map(|view| view.named_tables())
            .map(|table| table.name.to_lowercase())
            .collect();
        let mut order: Vec<usize> = (0..tables.len()).collect();
        order.sort_by_key(|&place| tables[place].name.to_lowercase());
        for place in order {
            let name = &tables[place].name;
            // A number too large to count on from is part of the name.
            let numbered = name.rsplit_once('_').and_then(|(stem, digits)| {
                let number: u64 = digits.parse().ok()?;
                (number.to_string() == digits && u32::try_from(number).is_ok())
                    .then_some((stem, number))
            });
            let (stem, last) = numbered.unwrap_or((name, 1));
            let mut number = last;
            let new = loop {
                number += 1;
                let candidate = format!("{stem}_{number}");
                if taken.insert(candidate.to_lowercase()) {
                    break candidate;
                }
            };
            tables[place].name = new;
        }
    }

    /// Adds `sheet` last. A shown sheet becomes the active one while the active sheet is hidden,
    /// so that a workbook built with its first sheets hidden opens on the first shown one.
    pub(crate) fn push_sheet(&mut self, sheet: Sheet) {
        let shown = sheet.visibility() == Visibility::Visible;
        self.sheets.push(sheet);
        let active_hidden = self
            .sheets
            .get(self.active)
            .is_some_and(|active| active.visibility() != Visibility::Visible);
        if shown && active_hidden {
            self.active = self.sheets.len() - 1;
        }
    }

    /// Moves the sheet that was pushed last to `position`, or leaves it last when `position` is
    /// beyond the last, and moves the names scoped to the sheets that follow. Returns where the
    /// sheet is.
    fn place_last_sheet(&mut self, position: usize) -> usize {
        let last = self.sheets.len() - 1;
        let at = position.min(last);
        self.sheets[at..].rotate_right(1);
        self.active = match self.active {
            active if active == last => at,
            active if active >= at => active + 1,
            active => active,
        };
        for name in &mut self.names {
            if let Some(scope) = name.scope.as_mut().filter(|scope| **scope >= at) {
                *scope += 1;
            }
            if name.base_sheet >= at && at < last {
                name.base_sheet += 1;
            }
        }
        at
    }

    /// Removes the sheet at index `sheet`, with the names scoped to it; the names scoped to the
    /// sheets after it follow them. It does not refuse to remove the last sheet and does not write
    /// `#REF!` in the formulas and names of the other sheets that read the one removed;
    /// `Operation::DeleteSheet` of `sheetrs-ops` does both.
    ///
    /// # Errors
    ///
    /// [`EditError`] when there is no sheet at `sheet`.
    pub fn remove_sheet(&mut self, sheet: usize) -> Result<(), EditError> {
        if sheet >= self.sheets.len() {
            return Err(EditError::NoSheet);
        }
        self.sheets.remove(sheet);
        if sheet < self.active {
            self.active -= 1;
        } else if sheet == self.active {
            self.active = self.shown_from(sheet);
        }
        self.names.retain(|name| name.scope != Some(sheet));
        for name in &mut self.names {
            if let Some(scope) = name.scope.as_mut().filter(|scope| **scope > sheet) {
                *scope -= 1;
            }
            // The base cell of the sheet removed goes to the sheet before it.
            if name.base_sheet >= sheet {
                name.base_sheet = name.base_sheet.saturating_sub(1);
            }
        }
        Ok(())
    }

    /// Moves the sheet at index `from` so that it ends at index `to`, or last when `to` is beyond
    /// the last; the sheets between move over by one and the names scoped to them follow.
    ///
    /// # Errors
    ///
    /// [`EditError`] when there is no sheet at `from`.
    pub fn move_sheet(&mut self, from: usize, to: usize) -> Result<(), EditError> {
        if from >= self.sheets.len() {
            return Err(EditError::NoSheet);
        }
        let to = to.min(self.sheets.len() - 1);
        let sheet = self.sheets.remove(from);
        self.sheets.insert(to, sheet);
        let moved = |at: usize| match at {
            at if at == from => to,
            at if from < to && at > from && at <= to => at - 1,
            at if from > to && at >= to && at < from => at + 1,
            at => at,
        };
        self.active = moved(self.active);
        for name in &mut self.names {
            if let Some(scope) = name.scope.as_mut() {
                *scope = moved(*scope);
            }
            name.base_sheet = moved(name.base_sheet);
        }
        Ok(())
    }

    /// Gives the sheet at index `sheet` the name `name`. The names scoped to the sheet follow it;
    /// nothing else of the workbook is rewritten.
    ///
    /// # Errors
    ///
    /// [`EditError`] when the sheet is not there.
    pub fn rename_sheet(&mut self, sheet: usize, name: &str) -> Result<(), EditError> {
        self.sheets
            .get_mut(sheet)
            .ok_or(EditError::NoSheet)?
            .set_name(name);
        Ok(())
    }

    /// Sets whether the sheet at index `sheet` is shown. Hiding the active sheet makes active the
    /// first shown sheet after it, or the last shown one before it, as the office does; with no
    /// other sheet shown it stays active.
    ///
    /// # Errors
    ///
    /// [`EditError`] when the sheet is not there.
    pub fn set_sheet_visibility(
        &mut self,
        sheet: usize,
        visibility: Visibility,
    ) -> Result<(), EditError> {
        self.sheets
            .get_mut(sheet)
            .ok_or(EditError::NoSheet)?
            .set_visibility(visibility);
        if sheet == self.active && visibility != Visibility::Visible {
            self.active = self.shown_from(sheet);
        }
        Ok(())
    }

    /// Marks the formula of the cell at `pos` of the sheet at index `sheet` as one whose result
    /// is calculated again, leaving its text as it is. Returns `false` when the cell holds no
    /// formula.
    ///
    /// # Errors
    ///
    /// [`EditError`] when the sheet is not there.
    pub fn mark_formula_stale(&mut self, sheet: usize, pos: CellPos) -> Result<bool, EditError> {
        Ok(self
            .sheets
            .get_mut(sheet)
            .ok_or(EditError::NoSheet)?
            .mark_formula_stale(pos))
    }

    /// Marks every array formula as one whose result is calculated again, so that the formulas
    /// that read it are calculated too.
    pub fn mark_array_formulas_stale(&mut self) {
        for sheet in &mut self.sheets {
            sheet.mark_array_formulas_stale();
        }
    }

    /// Marks every formula of the sheet at index `sheet` as one whose result is calculated again.
    ///
    /// # Errors
    ///
    /// [`EditError`] when the sheet is not there.
    pub fn mark_sheet_stale(&mut self, sheet: usize) -> Result<(), EditError> {
        self.sheets
            .get_mut(sheet)
            .ok_or(EditError::NoSheet)?
            .mark_formulas_stale();
        Ok(())
    }

    /// Confirms that [`Workbook::delete_lines`] can delete those lines of the sheet at index
    /// `sheet`, without changing anything.
    ///
    /// # Errors
    ///
    /// [`EditError`] when the sheet is not there, the span is out of range, or it cuts an array
    /// formula.
    pub fn check_deletion(
        &self,
        sheet: usize,
        line: Line,
        first: u32,
        count: u32,
    ) -> Result<(), EditError> {
        self.sheets
            .get(sheet)
            .ok_or(EditError::NoSheet)?
            .check_deletion(line, first, count)
    }

    /// Confirms that [`Workbook::insert_lines`] can insert those lines into the sheet at index
    /// `sheet`, without changing anything.
    ///
    /// # Errors
    ///
    /// [`EditError`] when the sheet is not there, the lines do not fit the sheet or would push a
    /// cell out of it, or the insertion is at a line that an array formula covers, its first one
    /// included.
    pub fn check_insertion(
        &self,
        sheet: usize,
        line: Line,
        first: u32,
        count: u32,
    ) -> Result<(), EditError> {
        self.sheets
            .get(sheet)
            .ok_or(EditError::NoSheet)?
            .check_insertion(line, first, count)
    }

    /// Gives every member of a shared formula group of the sheet at index `sheet` the text of
    /// its own formula, which `resolve` returns from the sheet, the position of the cell and its
    /// formula, and forgets the groups. Nothing changes when `resolve` gives no text for a member
    /// (the group has no valid anchor or its text cannot be read) or a text does not fit the tables.
    ///
    /// The core cannot read the grammar of a formula, so the caller supplies the text a member
    /// has once the anchor text is shifted to it.
    ///
    /// # Errors
    ///
    /// [`EditError`] when the sheet is not there, `resolve` gives nothing for a member
    /// ([`EditError::SharedFormulas`]) or the texts do not fit the tables.
    pub fn unshare_formulas<F>(&mut self, sheet: usize, mut resolve: F) -> Result<(), EditError>
    where
        F: FnMut(&SheetView<'_>, CellPos, FormulaRef<'_>) -> Option<String>,
    {
        let view = self.sheets().nth(sheet).ok_or(EditError::NoSheet)?;
        let mut members = Vec::new();
        for (pos, cell) in view.cells_by_column() {
            let Some(formula @ FormulaRef::Shared { .. }) = cell.formula else {
                continue;
            };
            members.push((
                pos,
                resolve(&view, pos, formula).ok_or(EditError::SharedFormulas)?,
            ));
        }
        let bytes = members.iter().map(|(_, text)| text.len()).sum();
        self.check_formula_room(members.len(), bytes)?;
        for (pos, text) in members {
            self.set_formula_text(sheet, pos, &text, false)?;
        }
        self.drop_shared_groups(sheet)
    }

    /// Forgets the shared formula groups of the sheet at index `sheet` once none of its cells
    /// belongs to one.
    ///
    /// # Errors
    ///
    /// [`EditError`] when the sheet is not there or a cell still belongs to a group.
    pub fn drop_shared_groups(&mut self, sheet: usize) -> Result<(), EditError> {
        self.sheets
            .get_mut(sheet)
            .ok_or(EditError::NoSheet)?
            .drop_shared_groups()
    }

    /// Gives the rows from `first` to `last` of the sheet at index `sheet` the attributes
    /// `attrs`, whatever they had.
    ///
    /// # Errors
    ///
    /// [`EditError`] when the sheet is not there.
    pub fn replace_row_attrs(
        &mut self,
        sheet: usize,
        first: u32,
        last: u32,
        attrs: &crate::LineAttrs,
    ) -> Result<(), EditError> {
        self.sheets
            .get_mut(sheet)
            .ok_or(EditError::NoSheet)?
            .replace_row_attrs(first, last, attrs);
        Ok(())
    }

    /// Gives the columns from `first` to `last` of the sheet at index `sheet` the attributes
    /// `attrs`, whatever they had.
    ///
    /// # Errors
    ///
    /// [`EditError`] when the sheet is not there.
    pub fn replace_column_attrs(
        &mut self,
        sheet: usize,
        first: u32,
        last: u32,
        attrs: &crate::LineAttrs,
    ) -> Result<(), EditError> {
        let attrs = crate::LineAttrs {
            visibility: match attrs.visibility {
                crate::LineVisibility::Filtered => crate::LineVisibility::Hidden,
                other => other,
            },
            ..attrs.clone()
        };
        self.sheets
            .get_mut(sheet)
            .ok_or(EditError::NoSheet)?
            .replace_column_attrs(first, last, &attrs);
        Ok(())
    }

    /// Forgets that the cells from `first` to `last` of the sheet at index `sheet` are the area
    /// of an array formula; the formulas of the cells stay until they are cleared.
    ///
    /// # Errors
    ///
    /// [`EditError`] when the sheet is not there.
    pub fn remove_array(
        &mut self,
        sheet: usize,
        first: CellPos,
        last: CellPos,
    ) -> Result<(), EditError> {
        self.sheets
            .get_mut(sheet)
            .ok_or(EditError::NoSheet)?
            .remove_array(first, last);
        Ok(())
    }

    /// Takes from the sheet at index `sheet` the merged areas whose first cell `gone` says.
    ///
    /// # Errors
    ///
    /// [`EditError::NoSheet`] when there is no sheet at `sheet`.
    pub fn remove_merged_areas(
        &mut self,
        sheet: usize,
        gone: impl Fn(CellPos) -> bool,
    ) -> Result<(), EditError> {
        let found = self.sheets.get_mut(sheet).ok_or(EditError::NoSheet)?;
        found.remove_merged_areas(gone);
        Ok(())
    }

    /// Merges on the sheet at index `sheet` each of `areas` that is more than one cell and
    /// overlaps no merged area.
    ///
    /// # Errors
    ///
    /// [`EditError::NoSheet`] when there is no sheet at `sheet`.
    pub fn add_merged_areas(
        &mut self,
        sheet: usize,
        areas: impl Iterator<Item = (CellPos, CellPos)>,
    ) -> Result<(), EditError> {
        let found = self.sheets.get_mut(sheet).ok_or(EditError::NoSheet)?;
        found.add_merged_areas(areas);
        Ok(())
    }

    /// Sets the data validations of the sheet at index `sheet`.
    ///
    /// # Errors
    ///
    /// [`EditError::NoSheet`] when there is no sheet at `sheet`.
    pub fn set_validations(
        &mut self,
        sheet: usize,
        validations: Vec<crate::Validation>,
    ) -> Result<(), EditError> {
        let found = self.sheets.get_mut(sheet).ok_or(EditError::NoSheet)?;
        found.set_validations(validations);
        Ok(())
    }

    /// Sets the conditional formats of the sheet at index `sheet`.
    ///
    /// # Errors
    ///
    /// [`EditError::NoSheet`] when there is no sheet at `sheet`.
    pub fn set_conditional_formats(
        &mut self,
        sheet: usize,
        formats: Vec<crate::ConditionalFormat>,
    ) -> Result<(), EditError> {
        let found = self.sheets.get_mut(sheet).ok_or(EditError::NoSheet)?;
        found.set_conditional_formats(formats);
        Ok(())
    }

    /// Writes again, with `rewrite`, each formula of the validations and of the conditions of the
    /// conditional formats of the sheet at index `sheet` that `rewrite` gives a text for.
    ///
    /// # Errors
    ///
    /// [`EditError::NoSheet`] when there is no sheet at `sheet`.
    pub fn rewrite_rule_formulas(
        &mut self,
        sheet: usize,
        rewrite: &dyn Fn(&str) -> Option<String>,
    ) -> Result<(), EditError> {
        let found = self.sheets.get_mut(sheet).ok_or(EditError::NoSheet)?;
        found.rewrite_rule_formulas(rewrite);
        Ok(())
    }

    /// Changes what the sheet at index `sheet` carries from its package.
    ///
    /// # Errors
    ///
    /// [`EditError`] when the sheet is not there.
    pub fn edit_sheet_opaque(
        &mut self,
        sheet: usize,
        change: impl FnOnce(&mut crate::SheetOpaque),
    ) -> Result<(), EditError> {
        let found = self.sheets.get_mut(sheet).ok_or(EditError::NoSheet)?;
        if let Some(opaque) = found.opaque_mut() {
            change(opaque);
        }
        Ok(())
    }

    /// Sets what the sheet at index `sheet` carries from a package, for a sheet that was added to
    /// the workbook. A [`SheetOpaque`](crate::SheetOpaque) without an `entry` is that of an added
    /// sheet: a writer registers its part and keeps what is around its cells.
    ///
    /// # Errors
    ///
    /// [`EditError::NoSheet`] when there is no sheet at `sheet`.
    pub fn frame_sheet(
        &mut self,
        sheet: usize,
        opaque: crate::SheetOpaque,
    ) -> Result<(), EditError> {
        let found = self.sheets.get_mut(sheet).ok_or(EditError::NoSheet)?;
        found.set_opaque(opaque);
        Ok(())
    }

    /// Deletes `count` rows or columns from `first` in the sheet at index `sheet`: the cells
    /// that follow move up or left, with the row attributes, styles and formatted texts.
    ///
    /// # Errors
    ///
    /// [`EditError`] when the sheet has shared formulas, or the deletion reaches part of an array
    /// formula; an array formula that lies whole inside the lines deleted is removed with them.
    pub fn delete_lines(
        &mut self,
        sheet: usize,
        line: Line,
        first: u32,
        count: u32,
    ) -> Result<(), EditError> {
        let found = self.sheets.get_mut(sheet).ok_or(EditError::NoSheet)?;
        // The office holds the columns up to the last one with a cell or a style of its own: those
        // that enter there, empty, have the default style also in the rows with a cell style.
        let held = match line {
            Line::Columns => found.held_columns(),
            Line::Rows => 0,
        };
        let trailing = found.trailing_column_style();
        found.delete_lines(line, first, count)?;
        // A column style that goes on to the last column stays where it is: the columns that
        // enter at the end of the sheet have it.
        if line == Line::Columns && trailing.is_some() {
            let left = count.min(crate::MAX_COLS.saturating_sub(first));
            if left > 0 {
                found.restyle_columns(crate::MAX_COLS - left, crate::MAX_COLS - 1, trailing);
            }
        }
        if first >= held {
            return Ok(());
        }
        let entered = held - count.min(held - first);
        if trailing.is_some() {
            found.restyle_columns(entered, held - 1, None);
        }
        let styled: Vec<(u32, u32)> = self
            .sheets()
            .nth(sheet)
            .ok_or(EditError::NoSheet)?
            .row_attrs()
            .filter(|(.., attrs)| attrs.style.is_some())
            .map(|(from, to, _)| (from, to))
            .collect();
        if styled.is_empty() {
            return Ok(());
        }
        let default = self.style_for(self.default_cell_style().clone());
        let found = self.sheets.get_mut(sheet).ok_or(EditError::NoSheet)?;
        for (from, to) in styled {
            let first = CellPos {
                row: from,
                col: entered,
            };
            let last = CellPos {
                row: to,
                col: held - 1,
            };
            found.cover_line_styles(first, last, default);
        }
        Ok(())
    }

    /// Inserts `count` empty rows or columns before `first` in the sheet at index `sheet`: the
    /// cells from there on move down or right, with the row attributes, styles and formatted
    /// texts. The new rows take the attributes and the cell styles of the row above, but whether
    /// the row they displace is shown, hidden by hand or filtered; the new columns take the cell
    /// styles and the column style of the column on their left.
    ///
    /// # Errors
    ///
    /// [`EditError`] when the sheet has shared formulas, the lines do not fit the sheet or would
    /// push a cell out of it, or the insertion is at a line that an array formula covers, its
    /// first one included.
    pub fn insert_lines(
        &mut self,
        sheet: usize,
        line: Line,
        first: u32,
        count: u32,
    ) -> Result<(), EditError> {
        // Rows before the first take the default cell style in the columns with a style.
        let styled = line == Line::Rows
            && first == 0
            && self
                .sheets
                .get(sheet)
                .is_some_and(Sheet::has_styled_columns);
        let default = if styled {
            self.style_for(self.default_cell_style().clone())
        } else {
            0
        };
        self.sheets
            .get_mut(sheet)
            .ok_or(EditError::NoSheet)?
            .insert_lines(line, first, count, default)
    }

    /// How the workbook counts serial dates.
    #[must_use]
    pub fn date_system(&self) -> DateSystem {
        self.date_system
    }

    /// What the package the workbook was read from holds besides the model, if the workbook was
    /// read from a package that carries it.
    #[must_use]
    pub fn opaque(&self) -> Option<&OpaquePackage> {
        self.opaque.as_ref()
    }

    /// Sets what the workbook carries from its package.
    pub fn set_opaque(&mut self, package: OpaquePackage) {
        self.opaque = Some(package);
    }

    /// The grammar of the formulas of the workbook.
    #[must_use]
    pub fn formula_grammar(&self) -> FormulaGrammar {
        self.grammar
    }

    /// Sets the grammar of the formulas of the workbook.
    pub fn set_formula_grammar(&mut self, grammar: FormulaGrammar) {
        self.grammar = grammar;
    }

    /// Marks every formula of the workbook stale, so that a recalculation calculates all of them.
    pub fn mark_formulas_stale(&mut self) {
        for sheet in &mut self.sheets {
            sheet.mark_formulas_stale();
        }
    }

    /// Sets how the workbook counts serial dates.
    pub fn set_date_system(&mut self, date_system: DateSystem) {
        self.date_system = date_system;
    }

    /// What is known of the file the workbook was read from.
    #[must_use]
    pub fn file_properties(&self) -> &FileProperties {
        &self.file
    }

    /// Replaces what is known of the file the workbook was read from; it is not written.
    pub fn set_file_properties(&mut self, file: FileProperties) {
        self.file = file;
    }

    /// The documents that formulas of the workbook refer to, each once, in the order they were
    /// found.
    #[must_use]
    pub fn external_links(&self) -> &[ExternalLink] {
        &self.external_links
    }

    /// The modules of macro code that the workbook holds, in the order they were found.
    #[must_use]
    pub fn macro_modules(&self) -> &[MacroModule] {
        &self.macro_modules
    }

    /// The security warning of the workbook: [`MACRO_WARNING`] when it holds macro code, which
    /// the model reads and lists and never runs, and `None` otherwise.
    #[must_use]
    pub fn security_warning(&self) -> Option<SecurityWarning> {
        (!self.macro_modules.is_empty()).then_some(MACRO_WARNING)
    }

    /// Records a module of macro code whose code is not read.
    pub fn add_macro_module(&mut self, module: MacroModule) {
        self.macro_modules.push(module);
        self.macro_code.push(None);
    }

    /// Records a module of macro code with its code.
    pub fn add_macro_module_with_code(&mut self, module: MacroModule, code: String) {
        self.macro_modules.push(module);
        self.macro_code.push(Some(code));
    }

    /// The code of the module at `index` of [`Workbook::macro_modules`] as the office gives it in
    /// its Basic library; `None` when the reader did not read it. The code of a VBA module has no
    /// `Attribute` lines, has line feeds, comes after the lines `Rem Attribute VBA_ModuleType=VBAModule`
    /// and `Option VBASupport 1`, and ends with a line feed when it is not empty; a Basic module is
    /// as it is stored. [`Workbook::macro_stored_code`] gives the code as the file stores it.
    #[must_use]
    pub fn macro_code(&self, index: usize) -> Option<std::borrow::Cow<'_, str>> {
        let code = self.macro_stored_code(index)?;
        if self.macro_modules.get(index)?.kind != MacroKind::Vba {
            return Some(std::borrow::Cow::Borrowed(code));
        }
        let body: String = code
            .split("\r\n")
            .filter(|line| !line.starts_with("Attribute "))
            .collect::<Vec<_>>()
            .join("\n");
        let end = if body.is_empty() { "" } else { "\n" };
        Some(std::borrow::Cow::Owned(format!(
            "Rem Attribute VBA_ModuleType=VBAModule\nOption VBASupport 1\n{body}{end}"
        )))
    }

    /// The code of the module at `index` of [`Workbook::macro_modules`], as the file stores it,
    /// with the `Attribute` lines and the line ends it has; `None` when the reader did not read it.
    #[must_use]
    pub fn macro_stored_code(&self, index: usize) -> Option<&str> {
        self.macro_code.get(index)?.as_deref()
    }

    /// The names of the workbook and of its sheets, in the order they were defined.
    #[must_use]
    pub fn names(&self) -> &[NamedExpression] {
        &self.names
    }

    /// Defines a name as `LibreOffice` loads it: when its scope already has a name that is the same
    /// by [`is_same_name`](crate::is_same_name), the new one is stored with `_0` after it, or `_1` and so on until
    /// it is unique. Returns the name as stored.
    pub fn define_name(&mut self, mut name: NamedExpression) -> &str {
        let taken = |names: &[NamedExpression], candidate: &str| {
            names.iter().any(|other| {
                other.scope == name.scope && crate::is_same_name(&other.name, candidate)
            })
        };
        if taken(&self.names, &name.name) {
            let base = name.name.clone();
            let mut number = 0_u32;
            loop {
                let candidate = format!("{base}_{number}");
                if !taken(&self.names, &candidate) {
                    name.name = candidate;
                    break;
                }
                number += 1;
            }
        }
        self.names.push(name);
        self.names.last().map_or("", |stored| stored.name.as_str())
    }

    /// Sets the automatic filter of the sheet at `index`, which a format that lists the filters
    /// after the sheets says; a position that is no sheet is ignored.
    pub fn set_sheet_autofilter(&mut self, index: usize, filter: crate::AutoFilter) {
        if let Some(sheet) = self.sheets.get_mut(index) {
            sheet.set_autofilter(filter);
        }
    }

    /// Defines a name as `LibreOffice` loads it from an ODS document: when its scope already has a
    /// name that is the same by [`is_same_name`](crate::is_same_name), the new definition replaces it.
    pub fn define_name_replacing(&mut self, name: NamedExpression) {
        self.names.retain(|other| {
            other.scope != name.scope || !crate::is_same_name(&other.name, &name.name)
        });
        self.names.push(name);
    }

    /// Removes the name `name`, compared by [`is_same_name`](crate::is_same_name), that belongs to `scope`. Returns
    /// `false` when its scope has no such name.
    pub fn remove_name(&mut self, name: &str, scope: Option<usize>) -> bool {
        let before = self.names.len();
        self.names
            .retain(|other| other.scope != scope || !crate::is_same_name(&other.name, name));
        self.names.len() != before
    }

    /// The name `name`, compared by [`is_same_name`](crate::is_same_name), that belongs to `scope`.
    fn name_mut(&mut self, scope: Option<usize>, name: &str) -> Option<&mut NamedExpression> {
        self.names
            .iter_mut()
            .find(|other| other.scope == scope && crate::is_same_name(&other.name, name))
    }

    /// Gives the name `name`, compared by [`is_same_name`](crate::is_same_name), that belongs to `scope` the name
    /// `new_name`, in the place it has in the list. Returns `false` when its scope has no such
    /// name.
    pub fn rename_name(&mut self, scope: Option<usize>, name: &str, new_name: &str) -> bool {
        self.name_mut(scope, name)
            .map(|found| new_name.clone_into(&mut found.name))
            .is_some()
    }

    /// Gives the name `name`, compared by [`is_same_name`](crate::is_same_name), that belongs to `scope` the
    /// expression `expression`, in the place it has in the list. Returns `false` when its scope
    /// has no such name.
    pub fn set_name_expression(
        &mut self,
        scope: Option<usize>,
        name: &str,
        expression: &str,
    ) -> bool {
        self.name_mut(scope, name)
            .map(|found| expression.clone_into(&mut found.expression))
            .is_some()
    }

    /// A number that is the same for two workbooks that have the same sheets, cells, formulas,
    /// row and column attributes, names, date system and settings of the calculation (all but the
    /// locale), and that differs, but for a collision,
    /// when they do not. It is not stable between versions.
    #[must_use]
    pub fn fingerprint(&self) -> u64 {
        use std::hash::{Hash, Hasher};
        let mut hasher = rustc_hash::FxHasher::default();
        self.date_system.hash(&mut hasher);
        for (number, cache) in &self.external_caches {
            (number, cache).hash(&mut hasher);
        }
        (self.grammar as u8).hash(&mut hasher);
        let settings = &self.settings;
        (
            settings.case_sensitive,
            settings.whole_cell,
            settings.search as u8,
            settings.precision_as_shown,
            settings.label_lookup,
            settings.cell_line_breaks,
            settings.iteration.enabled,
            settings.iteration.steps,
            settings.iteration.minimum_change.to_bits(),
            settings.calculation,
            settings.link_update,
            &settings.opaque,
        )
            .hash(&mut hasher);
        for sheet in self.sheets() {
            sheet.name().hash(&mut hasher);
            (sheet.visibility() as u8).hash(&mut hasher);
            for (pos, note) in sheet.notes() {
                (pos, note).hash(&mut hasher);
            }
            for (pos, cell) in sheet.cells_by_column() {
                (pos.row, pos.col, cell.stale).hash(&mut hasher);
                match cell.value {
                    crate::ValueRef::Empty => 0_u8.hash(&mut hasher),
                    crate::ValueRef::Number(number) => (1_u8, number.to_bits()).hash(&mut hasher),
                    crate::ValueRef::Bool(flag) => (2_u8, flag).hash(&mut hasher),
                    crate::ValueRef::Text(text) => (3_u8, text).hash(&mut hasher),
                    crate::ValueRef::Error(kind) => (4_u8, kind.as_text()).hash(&mut hasher),
                }
                match cell.formula {
                    None => 0_u8.hash(&mut hasher),
                    Some(crate::FormulaRef::Text(text)) => (1_u8, text).hash(&mut hasher),
                    Some(crate::FormulaRef::Shared { index }) => (2_u8, index).hash(&mut hasher),
                }
            }
            for (first, last) in sheet.array_areas() {
                (first, last).hash(&mut hasher);
            }
            sheet.dynamic_arrays().hash(&mut hasher);
            sheet.declared_dynamic_arrays().hash(&mut hasher);
            sheet.frozen_spills().hash(&mut hasher);
            sheet.validations().hash(&mut hasher);
            sheet.conditional_formats().hash(&mut hasher);
            (sheet.merged_areas(), sheet.is_protected()).hash(&mut hasher);
            sheet.named_tables().hash(&mut hasher);
            sheet.autofilter().hash(&mut hasher);
            sheet.print_setup().hash(&mut hasher);
            hash_styles(sheet, &mut hasher);
            for (first, last, attrs) in sheet.row_attrs() {
                (0_u8, first, last, attrs).hash(&mut hasher);
            }
            for (first, last, attrs) in sheet.column_attrs() {
                (1_u8, first, last, attrs).hash(&mut hasher);
            }
            sheet.default_column_width().hash(&mut hasher);
        }
        self.cell_styles.hash(&mut hasher);
        for name in &self.names {
            (&name.name, name.scope, &name.expression, name.hidden).hash(&mut hasher);
        }
        hasher.finish()
    }

    /// A number that is the same for two workbooks that have the same sheet names in the same
    /// order, formulas with the same texts at the same places, the same array areas and the same
    /// defined names, and that differs, but for a collision, when they do not. The values that
    /// cells hold, the cells without a formula and whether a formula is stale do not count, so a
    /// calculation, or a value that is written or emptied, does not change it, but for the spill of a dynamic array, which changes the area of its array. It is not stable between versions, and it costs a pass over the cells.
    #[must_use]
    pub fn structure_fingerprint(&self) -> u64 {
        use std::hash::{Hash, Hasher};
        let mut hasher = rustc_hash::FxHasher::default();
        for sheet in self.sheets() {
            sheet.name().hash(&mut hasher);
            for (pos, cell) in sheet.cells_by_column() {
                let formula = match cell.formula {
                    None => continue,
                    Some(crate::FormulaRef::Text(text)) => (0_u8, text, 0),
                    Some(crate::FormulaRef::Shared { index }) => (1_u8, "", index),
                };
                (pos.row, pos.col, formula).hash(&mut hasher);
            }
            for (first, last) in sheet.array_areas() {
                (first, last).hash(&mut hasher);
            }
            sheet.dynamic_arrays().hash(&mut hasher);
            sheet.declared_dynamic_arrays().hash(&mut hasher);
        }
        for name in &self.names {
            (&name.name, name.scope, &name.expression).hash(&mut hasher);
        }
        hasher.finish()
    }

    /// The number that tells this workbook from every other one of the process: a workbook that
    /// is read or created, and a clone, each have their own, and it does not change while the
    /// workbook is edited. Assigning another workbook to it (`*workbook = other`) gives it the
    /// identity of `other`; [`restore`](Self::restore) keeps its own.
    #[must_use]
    pub fn identity(&self) -> u64 {
        self.identity.0
    }

    /// Replaces everything the workbook holds by what `backup` holds, and keeps its
    /// [`identity`](Self::identity): it is the same workbook put back as it was. A plain
    /// assignment (`*workbook = backup`) would change the identity to the one of `backup`.
    pub fn restore(&mut self, backup: Self) {
        let identity = Identity(self.identity.0);
        *self = backup;
        self.identity = identity;
    }

    /// Records that a formula refers to the document at `target`, unless it is recorded, and
    /// gives its place in [`Workbook::external_links`].
    pub fn add_external_link(&mut self, target: &str) -> usize {
        if let Some(&place) = self.external_targets.get(target) {
            return place;
        }
        let place = self.external_links.len();
        self.external_targets.insert(target.to_owned(), place);
        self.external_links.push(ExternalLink {
            target: target.to_owned(),
        });
        place
    }

    /// Records that the number `number` of the formulas of XLSX (`[1]`) names the document at
    /// `target` (see [`Workbook::add_external_link`]).
    pub fn add_numbered_external_link(&mut self, number: usize, target: &str) {
        let place = self.add_external_link(target);
        self.external_numbers.insert(number, place);
    }

    /// Keeps what the file holds of the cells of the document of the number `number`.
    pub fn set_external_cache(&mut self, number: usize, cache: crate::ExternalCache) {
        self.external_caches.insert(number, cache);
    }

    /// What the file holds of the cells of the document of each number, in order.
    pub fn external_caches(&self) -> impl Iterator<Item = (usize, &crate::ExternalCache)> {
        self.external_caches
            .iter()
            .map(|(number, cache)| (*number, cache))
    }

    /// What the file holds of the cells of the document of the number `number`.
    #[must_use]
    pub fn external_cache(&self, number: usize) -> Option<&crate::ExternalCache> {
        self.external_caches.get(&number)
    }

    /// The place in [`Workbook::external_links`] of the document that the link of the number
    /// `number` of the formulas of XLSX names; `None` when no link of that number names one, and
    /// the formula then refers to no document, though `LibreOffice` lists the number as one.
    #[must_use]
    pub fn external_link_numbered(&self, number: usize) -> Option<usize> {
        self.external_numbers.get(&number).copied()
    }

    /// Each number of the formulas of XLSX with the place in [`Workbook::external_links`] of the
    /// document that it names, by number.
    #[must_use]
    pub fn external_link_numbers(&self) -> Vec<(usize, usize)> {
        let mut numbers: Vec<(usize, usize)> = self
            .external_numbers
            .iter()
            .map(|(number, place)| (*number, *place))
            .collect();
        numbers.sort_unstable();
        numbers
    }

    /// The number of the formulas of XLSX that names the document at `address`.
    #[must_use]
    pub fn external_number_of(&self, address: &str) -> Option<usize> {
        let place = *self.external_targets.get(address)?;
        self.external_numbers
            .iter()
            .filter(|(_, found)| **found == place)
            .map(|(number, _)| *number)
            .min()
    }

    /// The places in [`Workbook::external_links`] of the documents that `expression`, a formula
    /// or the expression of a name in the grammar of the workbook, refers to, each once, in the
    /// order of their first reference: by number in Office Open XML (see
    /// [`external_numbers`](crate::external_numbers)), by address in the others (see
    /// [`external_addresses`](crate::external_addresses)).
    #[must_use]
    pub fn external_links_in(&self, expression: &str) -> Vec<usize> {
        let places: Vec<usize> = match self.grammar {
            FormulaGrammar::Ooxml => crate::external_numbers(expression)
                .into_iter()
                .filter_map(|number| self.external_link_numbered(number))
                .collect(),
            FormulaGrammar::OpenFormula | FormulaGrammar::Native => {
                crate::external_addresses(expression)
                    .iter()
                    .filter_map(|address| self.external_targets.get(address).copied())
                    .collect()
            }
        };
        let mut seen = Vec::new();
        for place in places {
            if !seen.contains(&place) {
                seen.push(place);
            }
        }
        seen
    }
}

/// Feeds the styled cells of `sheet` to `hasher` by runs of rows, as a sheet can have far more of
/// them than a pass over each can take.
fn hash_styles(sheet: SheetView<'_>, hasher: &mut impl std::hash::Hasher) {
    use std::hash::Hash;
    let last = CellPos {
        row: crate::MAX_ROWS - 1,
        col: crate::MAX_COLS - 1,
    };
    let mut runs = sheet
        .styles_in(CellPos { row: 0, col: 0 }, last)
        .into_iter();
    let Some(mut held) = runs.next() else {
        return;
    };
    // Runs that touch are one, however they were recorded.
    for run in runs {
        if (run.col, run.style) == (held.col, held.style) && run.first == held.last + 1 {
            held.last = run.last;
        } else {
            (held.col, held.first, held.last, held.style).hash(hasher);
            held = run;
        }
    }
    (held.col, held.first, held.last, held.style).hash(hasher);
}

#[cfg(test)]
mod tests {
    use super::*;

    /// A workbook of the sheets `names`, with a formula `text` at `at` of the first, an array
    /// over `array` of it when given, a value `value` at B2 of it when given, and a name.
    fn structured(
        sheets: &[&str],
        text: &str,
        at: crate::CellPos,
        array: Option<(crate::CellPos, crate::CellPos)>,
        value: Option<f64>,
        name: &str,
    ) -> Workbook {
        let mut workbook = Workbook::new();
        for (index, sheet) in sheets.iter().enumerate() {
            let mut builder = workbook.sheet_builder(*sheet);
            if index == 0 {
                let formula = Cell {
                    value: Value::Number(1.0),
                    formula: Some(Formula::Text(text.to_owned())),
                    stale: false,
                };
                builder.set(at, &formula).expect("one cell fits");
                if let Some((first, last)) = array {
                    builder
                        .fill_array(first, last, "1+1")
                        .expect("the array fits");
                }
                if let Some(number) = value {
                    let cell = Cell {
                        value: Value::Number(number),
                        formula: None,
                        stale: false,
                    };
                    builder
                        .set(crate::CellPos { row: 1, col: 1 }, &cell)
                        .expect("one cell fits");
                }
            }
            builder.finish();
        }
        workbook.define_name_replacing(NamedExpression {
            name: name.to_owned(),
            scope: None,
            expression: "1".to_owned(),
            base: crate::CellPos { row: 0, col: 0 },
            base_sheet: 0,
            hidden: false,
        });
        workbook
    }

    const HERE: crate::CellPos = crate::CellPos { row: 4, col: 4 };
    const ARRAY: Option<(crate::CellPos, crate::CellPos)> = Some((
        crate::CellPos { row: 7, col: 7 },
        crate::CellPos { row: 8, col: 7 },
    ));

    /// The workbook of the sheets `S1` and `S2`, the formula `A1` at [`HERE`], the array
    /// [`ARRAY`] and the name `N`.
    fn base_structure() -> Workbook {
        structured(&["S1", "S2"], "A1", HERE, ARRAY, None, "N")
    }

    #[test]
    fn only_covering_the_line_styles_gives_the_default_style_to_written_cells()
    -> Result<(), EditError> {
        let mut workbook = Workbook::new();
        let percent = workbook.style_for(crate::CellStyle::with_format("0%"));
        let mut builder = workbook.sheet_builder("S1");
        let attrs = crate::LineAttrs {
            style: Some(percent),
            ..crate::LineAttrs::default()
        };
        builder.set_column_attrs(0, 0, &attrs);
        builder.finish();
        let pos = CellPos { row: 1, col: 0 };
        workbook.write_block(0, pos, pos, &crate::Block::default())?;
        let shown = |workbook: &Workbook| workbook.cell_style_of(0, pos).number_format.clone();
        assert_eq!(&*shown(&workbook), "0%");
        workbook.cover_line_styles(0, pos, pos)?;
        assert_eq!(&*shown(&workbook), "General");
        Ok(())
    }

    #[test]
    fn a_column_style_to_the_last_column_survives_deletions_past_the_content()
    -> Result<(), EditError> {
        let mut workbook = Workbook::new();
        let percent = workbook.style_for(crate::CellStyle::with_format("0%"));
        let mut builder = workbook.sheet_builder("S1");
        let attrs = crate::LineAttrs {
            style: Some(percent),
            ..crate::LineAttrs::default()
        };
        builder.set_column_attrs(5, crate::MAX_COLS - 1, &attrs);
        builder.finish();
        workbook.delete_lines(0, Line::Columns, 9, 1)?;
        workbook.delete_lines(0, Line::Columns, 1, 1)?;
        let last = CellPos {
            row: 0,
            col: crate::MAX_COLS - 1,
        };
        assert_eq!(&*workbook.cell_style_of(0, last).number_format, "0%");
        Ok(())
    }

    #[test]
    fn the_fingerprint_does_not_depend_on_how_runs_of_styles_are_split() {
        let styled = |runs: &[(u32, u32)]| {
            let mut workbook = Workbook::new();
            let mut builder = workbook.sheet_builder("S1");
            for &(first, last) in runs {
                builder.set_style_run(0, first, last, 1);
            }
            builder.finish();
            workbook.fingerprint()
        };
        assert_eq!(styled(&[(3, 4), (0, 2)]), styled(&[(0, 4)]));
    }

    #[test]
    fn rows_before_the_first_take_a_default_style_that_is_not_the_style_0()
    -> Result<(), Box<dyn std::error::Error>> {
        let mut workbook = Workbook::new();
        let percent = workbook.style_for(CellStyle::with_format("0%"));
        let default = CellStyle::with_format("0.000");
        workbook.set_default_cell_style(default.clone());
        let mut builder = workbook.sheet_builder("S1");
        let attrs = crate::LineAttrs {
            style: Some(percent),
            ..crate::LineAttrs::default()
        };
        builder.set_column_attrs(0, 0, &attrs);
        builder.finish();
        workbook.insert_lines(0, Line::Rows, 0, 1)?;
        let pos = CellPos { row: 0, col: 0 };
        assert_eq!(workbook.cell_style_of(0, pos), &default);
        Ok(())
    }

    #[test]
    fn the_structure_fingerprint_is_the_same_for_the_same_structure() {
        assert_eq!(
            base_structure().structure_fingerprint(),
            base_structure().structure_fingerprint()
        );
    }

    #[test]
    fn the_structure_fingerprint_changes_with_the_order_of_the_sheets() {
        let other = structured(&["S2", "S1"], "A1", HERE, ARRAY, None, "N");
        assert_ne!(
            base_structure().structure_fingerprint(),
            other.structure_fingerprint()
        );
    }

    #[test]
    fn the_structure_fingerprint_changes_with_the_name_of_a_sheet() {
        let other = structured(&["S1", "Other"], "A1", HERE, ARRAY, None, "N");
        assert_ne!(
            base_structure().structure_fingerprint(),
            other.structure_fingerprint()
        );
    }

    #[test]
    fn the_structure_fingerprint_changes_with_the_text_of_a_formula() {
        let other = structured(&["S1", "S2"], "A2", HERE, ARRAY, None, "N");
        assert_ne!(
            base_structure().structure_fingerprint(),
            other.structure_fingerprint()
        );
    }

    #[test]
    fn the_structure_fingerprint_changes_with_the_place_of_a_formula() {
        let moved = crate::CellPos { row: 5, col: 4 };
        let other = structured(&["S1", "S2"], "A1", moved, ARRAY, None, "N");
        assert_ne!(
            base_structure().structure_fingerprint(),
            other.structure_fingerprint()
        );
    }

    #[test]
    fn the_structure_fingerprint_changes_with_the_extent_of_an_array() {
        let longer = Some((
            crate::CellPos { row: 7, col: 7 },
            crate::CellPos { row: 9, col: 7 },
        ));
        let other = structured(&["S1", "S2"], "A1", HERE, longer, None, "N");
        assert_ne!(
            base_structure().structure_fingerprint(),
            other.structure_fingerprint()
        );
    }

    #[test]
    fn the_structure_fingerprint_changes_without_an_array() {
        let other = structured(&["S1", "S2"], "A1", HERE, None, None, "N");
        assert_ne!(
            base_structure().structure_fingerprint(),
            other.structure_fingerprint()
        );
    }

    #[test]
    fn the_structure_fingerprint_changes_with_the_name_of_the_workbook() {
        let other = structured(&["S1", "S2"], "A1", HERE, ARRAY, None, "M");
        assert_ne!(
            base_structure().structure_fingerprint(),
            other.structure_fingerprint()
        );
    }

    /// A value at a cell with no formula does not change it.
    #[test]
    fn the_structure_fingerprint_does_not_change_with_a_value_at_a_cell_with_no_formula() {
        let valued = structured(&["S1", "S2"], "A1", HERE, ARRAY, Some(9.0), "N");
        assert_eq!(
            base_structure().structure_fingerprint(),
            valued.structure_fingerprint()
        );
    }

    fn four_sheets() -> Workbook {
        let mut workbook = Workbook::new();
        for name in ["A", "B", "C", "D"] {
            workbook.sheet_builder(name).finish();
        }
        workbook
    }

    fn active_name(workbook: &Workbook) -> Option<String> {
        workbook
            .sheets()
            .nth(workbook.active_sheet())
            .map(|view| view.name().to_owned())
    }

    /// `B` is active and `N` is added before it.
    fn after_adding_before_the_active_sheet() -> Workbook {
        let mut workbook = four_sheets();
        assert_eq!(workbook.set_active_sheet(1), Ok(()));
        workbook.add_sheet("N", 0);
        workbook
    }

    fn after_moving_another_sheet() -> Workbook {
        let mut workbook = after_adding_before_the_active_sheet();
        assert_eq!(workbook.move_sheet(2, 4), Ok(()));
        workbook
    }

    fn after_removing_a_sheet_after_the_active_one() -> Workbook {
        let mut workbook = after_moving_another_sheet();
        workbook.add_sheet("M", 4);
        assert_eq!(workbook.remove_sheet(5), Ok(()));
        workbook
    }

    #[test]
    fn the_active_sheet_follows_its_sheet_when_one_is_added_before_it() {
        assert_eq!(
            active_name(&after_adding_before_the_active_sheet()).as_deref(),
            Some("B")
        );
    }

    #[test]
    fn the_active_sheet_follows_its_sheet_when_another_one_moves() {
        assert_eq!(
            active_name(&after_moving_another_sheet()).as_deref(),
            Some("B")
        );
    }

    #[test]
    fn the_active_sheet_moves_on_when_it_is_removed() {
        assert_eq!(
            active_name(&after_removing_a_sheet_after_the_active_one()).as_deref(),
            Some("M")
        );
    }

    #[test]
    fn the_active_sheet_moves_on_when_it_and_the_ones_after_it_are_hidden() {
        let mut workbook = after_removing_a_sheet_after_the_active_one();
        assert_eq!(workbook.set_sheet_visibility(3, Visibility::Hidden), Ok(()));
        assert_eq!(workbook.set_sheet_visibility(4, Visibility::Hidden), Ok(()));
        assert_eq!(active_name(&workbook).as_deref(), Some("C"));
    }

    #[test]
    fn a_workbook_built_with_its_first_sheet_hidden_opens_on_the_first_shown() {
        let mut workbook = Workbook::new();
        let mut hidden = workbook.sheet_builder("A");
        hidden.set_visibility(Visibility::Hidden);
        hidden.finish();
        workbook.sheet_builder("B").finish();
        workbook.sheet_builder("C").finish();
        assert_eq!(workbook.active_sheet(), 1);
    }

    #[test]
    fn two_workbooks_have_each_its_own_identity() {
        assert_ne!(Workbook::new().identity(), Workbook::new().identity());
    }

    #[test]
    fn a_clone_has_a_new_identity() {
        let workbook = Workbook::new();
        assert_ne!(workbook.identity(), workbook.clone().identity());
    }

    #[test]
    fn restoring_a_clone_keeps_the_identity() {
        let mut workbook = Workbook::new();
        let copy = workbook.clone();
        let identity = workbook.identity();
        workbook.restore(copy);
        assert_eq!(workbook.identity(), identity);
    }

    #[test]
    fn a_name_that_repeats_ignoring_case_is_numbered() {
        let mut workbook = Workbook::new();
        let mut define = |name: &str, scope| define_in(&mut workbook, name, scope);
        assert_eq!(define("Bb", None), "Bb");
        assert_eq!(define("bB", None), "bB_0");
    }

    #[test]
    fn each_repeat_of_a_name_ignoring_case_takes_the_next_number() {
        let mut workbook = Workbook::new();
        let mut define = |name: &str, scope| define_in(&mut workbook, name, scope);
        define("Bb", None);
        define("bB", None);
        assert_eq!(define("BB", None), "BB_1");
    }

    #[test]
    fn a_name_of_another_scope_is_not_numbered() {
        let mut workbook = Workbook::new();
        let mut define = |name: &str, scope| define_in(&mut workbook, name, scope);
        define("Bb", None);
        assert_eq!(define("Bb", Some(0)), "Bb");
    }

    /// The name `name` of `scope` defined in `workbook` as the constant 1, as it is written.
    fn define_in(workbook: &mut Workbook, name: &str, scope: Option<usize>) -> String {
        workbook
            .define_name(NamedExpression {
                name: name.to_owned(),
                scope,
                expression: "1".to_owned(),
                base: crate::CellPos { row: 0, col: 0 },
                base_sheet: 0,
                hidden: false,
            })
            .to_owned()
    }

    #[test]
    fn a_repeated_name_replaces_the_first_when_asked() {
        let mut workbook = Workbook::new();
        for (name, expression) in [("Bb", "1"), ("bB", "2")] {
            workbook.define_name_replacing(NamedExpression {
                name: name.to_owned(),
                scope: None,
                expression: expression.to_owned(),
                base: crate::CellPos { row: 0, col: 0 },
                base_sheet: 0,
                hidden: false,
            });
        }
        assert_eq!(workbook.names().len(), 1);
    }

    #[test]
    fn a_repeated_name_keeps_its_latest_spelling_when_it_replaces_the_first() {
        let mut workbook = Workbook::new();
        for (name, expression) in [("Bb", "1"), ("bB", "2")] {
            workbook.define_name_replacing(NamedExpression {
                name: name.to_owned(),
                scope: None,
                expression: expression.to_owned(),
                base: crate::CellPos { row: 0, col: 0 },
                base_sheet: 0,
                hidden: false,
            });
        }
        assert_eq!(workbook.names()[0].name, "bB");
    }

    fn workbook_with(number: f64, name: &str) -> Workbook {
        let mut workbook = Workbook::new();
        let mut sheet = workbook.sheet_builder("S1");
        let cell = Cell {
            value: Value::Number(number),
            formula: None,
            stale: false,
        };
        sheet
            .set(crate::CellPos { row: 0, col: 0 }, &cell)
            .expect("one cell fits");
        sheet.finish();
        workbook.define_name_replacing(NamedExpression {
            name: name.to_owned(),
            scope: None,
            expression: "1".to_owned(),
            base: crate::CellPos { row: 0, col: 0 },
            base_sheet: 0,
            hidden: false,
        });
        workbook
    }

    #[test]
    fn the_fingerprint_is_the_same_for_the_same_cells_and_names() {
        assert_eq!(
            workbook_with(1.0, "N").fingerprint(),
            workbook_with(1.0, "N").fingerprint()
        );
    }

    #[test]
    fn the_fingerprint_follows_the_cells() {
        assert_ne!(
            workbook_with(1.0, "N").fingerprint(),
            workbook_with(2.0, "N").fingerprint()
        );
    }

    #[test]
    fn the_fingerprint_follows_the_names() {
        assert_ne!(
            workbook_with(1.0, "N").fingerprint(),
            workbook_with(1.0, "M").fingerprint()
        );
    }

    fn workbook_with_rows_as(visibility: crate::LineVisibility) -> Workbook {
        use crate::LineAttrs;
        let mut workbook = workbook_with(1.0, "N");
        workbook
            .replace_row_attrs(
                0,
                2,
                3,
                &LineAttrs {
                    visibility,
                    ..LineAttrs::default()
                },
            )
            .expect("the rows are in the sheet");
        workbook
    }

    #[test]
    fn the_fingerprint_tells_a_hidden_row_from_a_shown_one() {
        use crate::LineVisibility::{Hidden, Shown};
        assert_ne!(
            workbook_with_rows_as(Shown).fingerprint(),
            workbook_with_rows_as(Hidden).fingerprint()
        );
    }

    #[test]
    fn the_fingerprint_tells_a_filtered_row_from_a_shown_one() {
        use crate::LineVisibility::{Filtered, Shown};
        assert_ne!(
            workbook_with_rows_as(Shown).fingerprint(),
            workbook_with_rows_as(Filtered).fingerprint()
        );
    }

    #[test]
    fn the_fingerprint_tells_a_filtered_row_from_a_hidden_one() {
        use crate::LineVisibility::{Filtered, Hidden};
        assert_ne!(
            workbook_with_rows_as(Hidden).fingerprint(),
            workbook_with_rows_as(Filtered).fingerprint()
        );
    }

    #[test]
    fn the_structure_fingerprint_does_not_tell_a_hidden_row_from_a_shown_one() {
        use crate::LineVisibility::{Hidden, Shown};
        assert_eq!(
            workbook_with_rows_as(Shown).structure_fingerprint(),
            workbook_with_rows_as(Hidden).structure_fingerprint()
        );
    }

    #[test]
    fn the_structure_fingerprint_does_not_tell_a_filtered_row_from_a_shown_one() {
        use crate::LineVisibility::{Filtered, Shown};
        assert_eq!(
            workbook_with_rows_as(Shown).structure_fingerprint(),
            workbook_with_rows_as(Filtered).structure_fingerprint()
        );
    }

    #[test]
    fn a_restored_workbook_has_the_fingerprint_of_the_one_it_restores() {
        use crate::LineVisibility::{Filtered, Shown};
        let mut restored = workbook_with_rows_as(Shown);
        restored.restore(workbook_with_rows_as(Filtered));
        assert_eq!(
            restored.fingerprint(),
            workbook_with_rows_as(Filtered).fingerprint()
        );
    }

    #[test]
    fn a_restored_workbook_keeps_its_identity() {
        use crate::LineVisibility::{Filtered, Shown};
        let mut restored = workbook_with_rows_as(Shown);
        let identity = restored.identity();
        restored.restore(workbook_with_rows_as(Filtered));
        assert_eq!(restored.identity(), identity);
    }

    #[test]
    fn an_error_text_of_a_known_kind_is_that_kind() {
        assert_eq!(ErrorKind::from_text("#REF!"), ErrorKind::Ref);
    }

    #[test]
    fn an_error_text_outside_the_known_kinds_is_kept_as_other() {
        assert_eq!(
            ErrorKind::from_text("#SPILL!"),
            ErrorKind::Other("#SPILL!".into())
        );
    }

    #[test]
    fn an_error_of_the_other_kind_gives_back_its_text() {
        assert_eq!(ErrorKind::Other("#SPILL!".into()).as_text(), "#SPILL!");
    }
}
