//! Writer of workbooks as ODS packages.
//!
//! A workbook is written as `LibreOffice` writes it: every table with its cells in row order,
//! repeated rows and cells for the gaps, and the names of the workbook after the tables.

use std::borrow::Cow;
use std::collections::BTreeMap;
use std::collections::{BTreeSet, HashMap, HashSet};
use std::fmt::Write as _;
use std::io::{Cursor, Seek, Write};
use std::iter::Peekable;

use quick_xml::events::Event;
use quick_xml::{Reader, XmlVersion};
use sheetrs_core::{
    AxisRef, CachedValue, CellPos, CellRef, CellStyle, CellView, DateSystem, ErrorKind,
    FormulaGrammar, FormulaRef, LineAttrs, LineVisibility, MAX_COLS, MAX_ROWS, NamedExpression,
    OpaquePackage, PackageFormat, SheetView, Size, ValueRef, Visibility, Workbook,
};
use zip::CompressionMethod;
use zip::ZipArchive;
use zip::write::{SimpleFileOptions, ZipWriter};

use crate::Error;
use crate::validation::Bands;
use sheetrs_formula::TablePlace;

const NAMESPACES: &str = r#"xmlns:xlink="http://www.w3.org/1999/xlink" xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:calcext="urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0" xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1.2" xmlns:number="urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" xmlns:loext="urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0""#;
const MIME_TYPE: &str = "application/vnd.oasis.opendocument.spreadsheet";
/// The version of the format of the packages the writer starts.
const ODF_VERSION: &str = "1.4";
const MANIFEST_PART: &str = "META-INF/manifest.xml";
const SETTINGS_PART: &str = "settings.xml";
const FLUSH_BYTES: usize = 1 << 16;
/// The name of the style that hides a table.
const HIDDEN_STYLE: &str = "ta_hidden";

/// The styles that give the rows and columns of a workbook their sizes, each once.
#[derive(Default)]
struct LineStyles {
    /// The sizes of the row styles, in the order of their names.
    rows: Vec<(u64, bool)>,
    /// The sizes of the column styles, in the order of their names.
    columns: Vec<(u64, bool)>,
    /// The number of the style of each size, for rows and for columns.
    numbers: HashMap<(Axis, (u64, bool)), usize>,
    /// The twips of the digit of the default font of the workbook.
    digit: f64,
}

/// Whether a style is for rows or for columns.
#[derive(Clone, Copy, PartialEq, Eq, Hash)]
enum Axis {
    Rows,
    Columns,
}

impl LineStyles {
    fn new(workbook: &Workbook) -> Self {
        let mut styles = Self {
            digit: workbook.digit_twips(),
            ..Self::default()
        };
        for sheet in workbook.sheets() {
            for (_, _, attrs) in sheet.row_attrs() {
                styles.note(Axis::Rows, attrs);
            }
            let default = sheet_default_width(sheet);
            if let Some(size) = default {
                styles.note(Axis::Columns, &default_attrs(size));
            }
            for (_, _, attrs) in sheet.column_attrs() {
                styles.note(Axis::Columns, &with_default_width(attrs, default));
            }
        }
        styles
    }

    fn key(&self, attrs: &LineAttrs) -> Option<(u64, bool)> {
        attrs
            .size
            .map(|size| (size.in_points_with(self.digit).to_bits(), attrs.custom))
    }

    fn note(&mut self, axis: Axis, attrs: &LineAttrs) {
        let Some(key) = self.key(attrs) else { return };
        let known = match axis {
            Axis::Rows => &mut self.rows,
            Axis::Columns => &mut self.columns,
        };
        if let std::collections::hash_map::Entry::Vacant(entry) = self.numbers.entry((axis, key)) {
            known.push(key);
            entry.insert(known.len());
        }
    }

    /// The `style:style` elements of the sizes.
    fn elements(&self) -> String {
        let mut out = String::new();
        for (index, (bits, custom)) in self.rows.iter().enumerate() {
            let _ = write!(
                out,
                r#"<style:style style:name="ro{}" style:family="table-row"><style:table-row-properties style:row-height="{}" style:use-optimal-row-height="{}"/></style:style>"#,
                index + 1,
                centimeters(f64::from_bits(*bits)),
                !custom
            );
        }
        for (index, (bits, custom)) in self.columns.iter().enumerate() {
            let _ = write!(
                out,
                r#"<style:style style:name="co{}" style:family="table-column"><style:table-column-properties style:column-width="{}" style:use-optimal-column-width="{}"/></style:style>"#,
                index + 1,
                centimeters(f64::from_bits(*bits)),
                !custom
            );
        }
        out
    }

    /// The attributes of a row or column element: its style, when it has a size, and whether it
    /// is collapsed or filtered.
    fn attributes(&self, attrs: &LineAttrs, axis: Axis) -> String {
        let prefix = match axis {
            Axis::Rows => "ro",
            Axis::Columns => "co",
        };
        let mut out = String::new();
        if let Some(number) = self
            .key(attrs)
            .and_then(|key| self.numbers.get(&(axis, key)))
        {
            let _ = write!(out, r#" table:style-name="{prefix}{number}""#);
        }
        // The office takes the default style of a column only: the cells of a row name theirs.
        if let Some(style) = attrs.style.filter(|_| axis == Axis::Columns) {
            let _ = write!(out, r#" table:default-cell-style-name="ce{style}""#);
        }
        match attrs.visibility {
            LineVisibility::Shown => {}
            LineVisibility::Hidden => out.push_str(r#" table:visibility="collapse""#),
            LineVisibility::Filtered => out.push_str(r#" table:visibility="filter""#),
        }
        out
    }
}

/// The name of the number style of `General`.
const GENERAL_DATA: &str = "NFG";

/// The number styles of the number formats of the workbook, and the cell style of each, with its
/// format, protection and colors, named `ce` and the number of the style.
fn cell_styles(workbook: &Workbook) -> String {
    let mut out = String::new();
    let boolean_code = sheetrs_formula::boolean_code(workbook.locale());
    // Under a `Default` with a format of its own, `General` has to be said too.
    let says_general = &*workbook.default_cell_style().number_format != "General";
    if says_general {
        let _ = write!(
            out,
            r#"<number:number-style style:name="{GENERAL_DATA}"><number:number number:min-integer-digits="1"/></number:number-style>"#
        );
    }
    for (index, style) in workbook.cell_styles().iter().enumerate() {
        let code = &style.number_format;
        let data = format!("NF{index}");
        // The words of a boolean, which the office tells apart from a text only by its own style.
        let boolean = **code == *boolean_code;
        let styled = crate::numwrite::render(
            &data,
            if boolean { "BOOLEAN" } else { code },
            &workbook.document_locale(),
        );
        if let Some(elements) = &styled {
            out.push_str(elements);
        }
        let _ = write!(
            out,
            r#"<style:style style:name="ce{index}" style:family="table-cell""#
        );
        if styled.is_some() {
            let _ = write!(out, r#" style:data-style-name="{data}""#);
        } else if says_general {
            let _ = write!(out, r#" style:data-style-name="{GENERAL_DATA}""#);
        }
        let _ = write!(out, ">{}</style:style>", cell_properties(style));
    }
    out
}

/// The style `Default` of a workbook whose default style is not `General`, locked without colors,
/// which the cells without a style take; empty for one that is.
fn default_style(workbook: &Workbook) -> String {
    let style = workbook.default_cell_style();
    if *style == CellStyle::default() {
        return String::new();
    }
    let data = crate::numwrite::render("NFD", &style.number_format, &workbook.document_locale());
    let named = data
        .as_ref()
        .map_or("", |_| r#" style:data-style-name="NFD""#);
    format!(
        r#"{}<style:style style:name="Default" style:family="table-cell"{named}>{}</style:style>"#,
        data.unwrap_or_default(),
        cell_properties(style)
    )
}

/// The protection and colors of a cell style, every one said: what a style leaves out is what the
/// style `Default` of the package has.
fn cell_properties(style: &CellStyle) -> String {
    let protect = match (style.protection.locked, style.protection.formula_hidden) {
        (true, false) => "protected",
        (false, false) => "none",
        (true, true) => "protected formula-hidden",
        (false, true) => "formula-hidden",
    };
    let background = style.background.map_or_else(
        || "transparent".to_owned(),
        |color| format!("#{:06x}", color.0),
    );
    let text = style.font_color.map_or_else(
        || r#"style:use-window-font-color="true""#.to_owned(),
        |color| format!(r##"fo:color="#{:06x}""##, color.0),
    );
    format!(
        r#"<style:table-cell-properties style:cell-protect="{protect}" fo:background-color="{background}"/><style:text-properties {text}/>"#
    )
}

/// A length in points as ODS writes it, in centimeters.
fn centimeters(points: f64) -> String {
    format!("{:.4}cm", points * 2.54 / 72.0)
}

/// Writes the formulas of a workbook in the grammar of ODS, whichever grammar they are in.
struct Translator<'a> {
    /// The workbook, whose tables the structured references read.
    workbook: &'a Workbook,
    from: FormulaGrammar,
    names: Vec<String>,
    sheets: Vec<String>,
}

impl<'w> Translator<'w> {
    fn new(workbook: &'w Workbook) -> Self {
        Self {
            workbook,
            from: workbook.formula_grammar(),
            names: workbook
                .names()
                .iter()
                .map(|name| name.name.clone())
                .collect(),
            sheets: workbook
                .sheets()
                .map(|view| view.name().to_owned())
                .collect(),
        }
    }

    fn context<'a>(names: &'a [&'a str], sheets: &'a [&'a str]) -> sheetrs_formula::Context<'a> {
        sheetrs_formula::Context {
            names,
            sheets: Some(sheets),
        }
    }

    /// The expression of a name in the grammar of ODS, and whether it is a range.
    fn name(&self, expression: &str) -> (String, bool) {
        let names: Vec<&str> = self.names.iter().map(String::as_str).collect();
        let sheets: Vec<&str> = self.sheets.iter().map(String::as_str).collect();
        match self.from {
            FormulaGrammar::Ooxml
                if let Some(written) =
                    self.resolved(expression, CellPos { row: 0, col: 0 }, TablePlace::Base) =>
            {
                let dialect = sheetrs_formula::Dialect::OpenFormula;
                // The office writes a name of another document as an expression.
                if sheetrs_formula::reads_link(&written) {
                    (sheetrs_formula::print(&written, dialect), false)
                } else {
                    let found = sheetrs_formula::print_name(&written, dialect);
                    (found.text, found.is_range)
                }
            }
            FormulaGrammar::Ooxml => {
                let found = sheetrs_formula::translate_name(
                    expression,
                    sheetrs_formula::Dialect::Ooxml,
                    sheetrs_formula::Dialect::OpenFormula,
                    Self::context(&names, &sheets),
                );
                (found.text, found.is_range)
            }
            _ => {
                let closed = sheetrs_formula::close_brackets(expression);
                let expression = closed.as_deref().unwrap_or(expression);
                // A reference and nothing else is a range with its address, also when an operation
                // left it in brackets, as a formula writes it. One of another document, and the
                // error typed for a name, are expressions.
                let context = Self::context(&names, &sheets);
                let dialect = sheetrs_formula::Dialect::OpenFormula;
                let range = sheetrs_formula::parse_name(expression, dialect, context)
                    .ok()
                    .filter(|parsed| expression != "#REF!" && !sheetrs_formula::reads_link(parsed))
                    .map(|parsed| sheetrs_formula::print_name(&parsed, dialect))
                    .filter(|found| found.is_range);
                // An address without brackets is written as the file held it, whose sheet may
                // be relative.
                match range {
                    Some(found) if expression.starts_with('[') => (found.text, true),
                    range => (expression.to_owned(), range.is_some()),
                }
            }
        }
    }

    /// The body of a formula of a validation, without `=` or `of:=`, in the grammar of ODS.
    fn body(&self, text: &str) -> Result<String, Error> {
        match self.from {
            FormulaGrammar::OpenFormula => {
                Ok(sheetrs_formula::close_brackets(text).unwrap_or_else(|| text.to_owned()))
            }
            _ => Ok(self
                .text(text)?
                .strip_prefix("of:=")
                .map_or_else(|| text.to_owned(), str::to_owned)),
        }
    }

    fn text<'a>(&self, text: &'a str) -> Result<Cow<'a, str>, Error> {
        self.translated(text, CellPos { row: 0, col: 0 }, TablePlace::Base)
    }

    /// The formula `text`, written in `place` at `at`, in the grammar of ODS.
    fn translated<'a>(
        &self,
        text: &'a str,
        at: CellPos,
        place: TablePlace,
    ) -> Result<Cow<'a, str>, Error> {
        let names: Vec<&str> = self.names.iter().map(String::as_str).collect();
        let sheets: Vec<&str> = self.sheets.iter().map(String::as_str).collect();
        match self.from {
            FormulaGrammar::OpenFormula => {
                Ok(sheetrs_formula::close_brackets(text).map_or(Cow::Borrowed(text), Cow::Owned))
            }
            FormulaGrammar::Ooxml if let Some(written) = self.resolved(text, at, place) => {
                Ok(Cow::Owned(format!(
                    "of:={}",
                    sheetrs_formula::print(&written, sheetrs_formula::Dialect::OpenFormula)
                )))
            }
            FormulaGrammar::Ooxml => sheetrs_formula::translate(
                text,
                sheetrs_formula::Dialect::Ooxml,
                sheetrs_formula::Dialect::OpenFormula,
                Self::context(&names, &sheets),
            )
            .map(Cow::Owned)
            .map_err(|_| Error::Unsupported("a formula cannot be read".to_owned())),
            FormulaGrammar::Native => Err(Error::Unsupported(
                "a formula is not in the grammar of ODS".to_owned(),
            )),
        }
    }

    /// The formula `text`, of the cell at `at`, in the grammar of ODS, when it holds what the
    /// text alone cannot be translated from: a structured reference, written as the cells that
    /// it reads, or a reference to another document, written by its address.
    fn resolved(
        &self,
        text: &str,
        at: CellPos,
        place: TablePlace,
    ) -> Option<sheetrs_formula::ast::Expr> {
        let tables = self
            .workbook
            .sheets()
            .any(|view| !view.named_tables().is_empty());
        let no_links = self.workbook.external_links().is_empty();
        if self.from != FormulaGrammar::Ooxml || (!tables && no_links) {
            return None;
        }
        let names: Vec<&str> = self.names.iter().map(String::as_str).collect();
        let sheets: Vec<&str> = self.sheets.iter().map(String::as_str).collect();
        let parsed = sheetrs_formula::parse_as_loaded(
            text,
            sheetrs_formula::Dialect::Ooxml,
            Self::context(&names, &sheets),
        )
        .ok()?;
        let expanded = sheetrs_formula::expand_tables(self.workbook, parsed.clone(), at, place)?;
        let written = sheetrs_formula::address_links(self.workbook, &expanded);
        (written != parsed).then(|| sheetrs_formula::unread_missing_sheets(&written, &sheets))
    }

    /// The formula of the cell at `at`, which holds the formula of the group whose first cell is
    /// `anchor`, with the text `anchor_text`.
    fn shared(
        &self,
        anchor_text: &str,
        anchor: CellPos,
        at: CellPos,
    ) -> Result<Cow<'static, str>, Error> {
        let names: Vec<&str> = self.names.iter().map(String::as_str).collect();
        let sheets: Vec<&str> = self.sheets.iter().map(String::as_str).collect();
        match self.from {
            FormulaGrammar::Ooxml => {
                let rows = i64::from(at.row) - i64::from(anchor.row);
                let columns = i64::from(at.col) - i64::from(anchor.col);
                let context = Self::context(&names, &sheets);
                let Ok(expression) = sheetrs_formula::parse_as_loaded(
                    anchor_text,
                    sheetrs_formula::Dialect::Ooxml,
                    context,
                ) else {
                    // The office moves the references that it reads in a text that it does not.
                    let moved = sheetrs_formula::rewrite_references(
                        anchor_text,
                        sheetrs_formula::Dialect::Ooxml,
                        context,
                        &|reference| sheetrs_formula::shift(reference, rows, columns),
                    );
                    return self
                        .translated(
                            moved.as_deref().unwrap_or(anchor_text),
                            at,
                            TablePlace::Cell,
                        )
                        .map(|written| Cow::Owned(written.into_owned()));
                };
                let moved = sheetrs_formula::shift(&expression, rows, columns);
                let expanded = sheetrs_formula::expand_tables(
                    self.workbook,
                    moved.clone(),
                    at,
                    TablePlace::Cell,
                );
                Ok(Cow::Owned(format!(
                    "of:={}",
                    sheetrs_formula::print(
                        &sheetrs_formula::address_links(
                            self.workbook,
                            expanded.as_ref().unwrap_or(&moved)
                        ),
                        sheetrs_formula::Dialect::OpenFormula
                    )
                )))
            }
            _ => Err(Error::Unsupported(
                "a group of formulas is not in the grammar of ODS".to_owned(),
            )),
        }
    }
}

/// Writes `workbook` to `destination` as an ODS package.
///
/// A workbook read from an ODS package is written back into it: the entries other than
/// `content.xml` are copied as they were read, except `styles.xml` (and the manifest, when it has to
/// list a `styles.xml` that the package lacked), which hold the locale of the workbook when it is not
/// the one they had, and `content.xml` is copied as it was read while
/// the workbook is as it was read (see [`sheetrs_core::Workbook::fingerprint`]), and is written
/// from the model otherwise.
///
/// # Errors
///
/// [`Error::Unsupported`] when the workbook has formulas that are not in the grammar of ODS, or
/// widths in digits of a default font that was not applied (`Workbook::default_font_issue`),
/// and [`Error::Zip`] or [`Error::Io`] when the package cannot be written.
pub fn write<W: Write + Seek>(workbook: &Workbook, destination: W) -> Result<(), Error> {
    if let Some(issue) = workbook.default_font_issue()
        && workbook.has_column_sizes(true)
    {
        return Err(Error::Unsupported(format!(
            "the widths of the columns count with a default font that was not applied: {issue}"
        )));
    }
    if workbook.formula_grammar() == FormulaGrammar::Native && !workbook.names().is_empty() {
        return Err(Error::Unsupported(
            "a name is not in a grammar that is read".to_owned(),
        ));
    }
    let mut archive = ZipWriter::new(destination);
    let stored = SimpleFileOptions::default().compression_method(CompressionMethod::Stored);
    let deflated = SimpleFileOptions::default().compression_method(CompressionMethod::Deflated);
    let package = workbook
        .opaque()
        .filter(|package| package.format == PackageFormat::Ods);
    let version = package.map_or_else(|| ODF_VERSION.to_owned(), declared_version);
    // The media type goes first and is not compressed, which is how readers recognise the format.
    archive.start_file("mimetype", stored)?;
    archive.write_all(MIME_TYPE.as_bytes())?;
    let active_name = workbook
        .sheets()
        .nth(workbook.active_sheet())
        .map(|view| view.name());
    if let Some(package) = package {
        let locale = workbook.settings().locale.as_ref();
        let styles = locale.map(|locale| package_styles(package, locale, &version));
        let styles = styles.transpose()?.flatten();
        let (settings, added_settings) = package_settings(workbook, package, active_name);
        let added_styles = styles.is_some() && !has_part(package, "styles.xml");
        for part in package.parts.iter().filter(|part| part.name != "mimetype") {
            archive.start_file(part.name.as_str(), deflated)?;
            match (&styles, &settings, part.name.as_str()) {
                (_, Some(changed), SETTINGS_PART) | (Some(changed), _, "styles.xml") => {
                    archive.write_all(changed)?;
                }
                (_, _, MANIFEST_PART) if added_styles || added_settings.is_some() => {
                    let mut manifest = part.bytes.clone();
                    if added_styles {
                        manifest = manifest_listing(&manifest, "styles.xml")?;
                    }
                    if added_settings.is_some() {
                        manifest = manifest_listing(&manifest, SETTINGS_PART)?;
                    }
                    archive.write_all(&manifest)?;
                }
                _ => archive.write_all(&part.bytes)?,
            }
        }
        if let (Some(changed), true) = (&styles, added_styles) {
            archive.start_file("styles.xml", deflated)?;
            archive.write_all(changed)?;
        }
        if let Some(name) = added_settings {
            archive.start_file(SETTINGS_PART, deflated)?;
            archive.write_all(crate::properties::settings_part(name, &version).as_bytes())?;
        }
        match &package.pristine {
            Some(pristine) if pristine.fingerprint == workbook.fingerprint() => {
                let mut source = ZipArchive::new(Cursor::new(pristine.entry.as_slice()))?;
                archive.raw_copy_file(source.by_index_raw(0)?)?;
            }
            _ => {
                archive.start_file("content.xml", deflated)?;
                write_content(&mut archive, workbook, &version)?;
            }
        }
    } else {
        // The office opens on the first shown table when no settings name another.
        let active_name = active_name.filter(|_| {
            crate::properties::settled_active_sheet(workbook, &[]) != workbook.active_sheet()
        });
        archive.start_file(MANIFEST_PART, deflated)?;
        let locale = workbook.settings().locale.as_ref();
        let mut named = crate::conditional::styles(workbook);
        named.push_str(&default_style(workbook));
        let styled = locale.is_some() || !named.is_empty();
        archive.write_all(manifest(styled, active_name.is_some()).as_bytes())?;
        if styled {
            archive.start_file("styles.xml", deflated)?;
            archive.write_all(crate::styles::part(locale, &named, &version).as_bytes())?;
        }
        if let Some(name) = active_name {
            archive.start_file(SETTINGS_PART, deflated)?;
            archive.write_all(crate::properties::settings_part(name, &version).as_bytes())?;
        }
        archive.start_file("content.xml", deflated)?;
        write_content(&mut archive, workbook, &version)?;
    }
    archive.finish()?;
    Ok(())
}

/// The `settings.xml` of `package` rewritten to open on the sheet `active_name` of `workbook`,
/// when the package has one that opens on another sheet; and the name of that sheet when the
/// package has none and would open on another sheet, the first shown table, so that settings
/// are added.
fn package_settings<'a>(
    workbook: &Workbook,
    package: &OpaquePackage,
    active_name: Option<&'a str>,
) -> (Option<Vec<u8>>, Option<&'a str>) {
    let rewritten = package
        .parts
        .iter()
        .find(|part| part.name == SETTINGS_PART)
        .filter(|part| {
            crate::properties::settled_active_sheet(workbook, &part.bytes)
                != workbook.active_sheet()
        })
        .zip(active_name)
        .and_then(|(part, name)| crate::properties::with_active_sheet(&part.bytes, name));
    let added = active_name.filter(|_| {
        !has_part(package, SETTINGS_PART)
            && crate::properties::settled_active_sheet(workbook, &[]) != workbook.active_sheet()
    });
    (rewritten, added)
}

fn has_part(package: &OpaquePackage, name: &str) -> bool {
    package.parts.iter().any(|part| part.name == name)
}

/// The `styles.xml` that holds `locale`, or `None` when the one of the package already holds it:
/// that part is edited and the rest of it kept, and a package without one gets the part that
/// `styles::part` writes.
fn package_styles(
    package: &OpaquePackage,
    locale: &sheetrs_core::Locale,
    version: &str,
) -> Result<Option<Vec<u8>>, Error> {
    let Some(existing) = package.parts.iter().find(|part| part.name == "styles.xml") else {
        return Ok(Some(
            crate::styles::part(Some(locale), "", version).into_bytes(),
        ));
    };
    if crate::styles::document_locale(existing.bytes.as_slice()).map(|read| read.tag())
        == Some(locale.tag())
    {
        return Ok(None);
    }
    crate::styles::with_locale(&existing.bytes, locale)
        .map(Some)
        .map_err(|message| Error::Unsupported(format!("the locale cannot be written: {message}")))
}

/// The manifest of a package with the entry of the XML part `name` added before the end of its
/// root element, with the prefix that the root has; the manifest as it was when it lists that
/// part already.
fn manifest_listing(manifest: &[u8], name: &str) -> Result<Vec<u8>, Error> {
    let fail =
        |message: String| Error::Unsupported(format!("the manifest cannot list {name}: {message}"));
    let mut reader = Reader::from_reader(manifest);
    let mut events = Vec::new();
    let mut buffer = Vec::new();
    loop {
        buffer.clear();
        match reader
            .read_event_into(&mut buffer)
            .map_err(|error| fail(error.to_string()))?
        {
            Event::Eof => break,
            event => events.push(event.into_owned()),
        }
    }
    let lists_part = events.iter().any(|event| match event {
        Event::Start(tag) | Event::Empty(tag) => {
            tag.local_name().as_ref() == "file-entry"
                && tag
                    .attributes()
                    .flatten()
                    .any(|attribute| attribute.value.as_ref() == name)
        }
        _ => false,
    });
    if lists_part {
        return Ok(manifest.to_vec());
    }
    let entry = |root: &str| {
        let prefix = root
            .split_once(':')
            .map_or(String::new(), |(prefix, _)| format!("{prefix}:"));
        format!(r#"<{prefix}file-entry {prefix}full-path="{name}" {prefix}media-type="text/xml"/>"#)
    };
    let mut writer = quick_xml::Writer::new(Vec::new());
    let mut depth = 0_usize;
    for event in events {
        let write = |writer: &mut quick_xml::Writer<Vec<u8>>, event: Event<'_>| {
            writer
                .write_event(event)
                .map_err(|error| fail(error.to_string()))
        };
        let raw = |writer: &mut quick_xml::Writer<Vec<u8>>, text: &str| {
            std::io::Write::write_all(writer.get_mut(), text.as_bytes())
                .map_err(|error| fail(error.to_string()))
        };
        match &event {
            Event::Start(_) => depth += 1,
            Event::End(end) => {
                depth = depth.saturating_sub(1);
                if depth == 0 {
                    raw(&mut writer, &entry(end.name().as_ref()))?;
                }
            }
            Event::Empty(tag) if depth == 0 => {
                // An empty root is opened to hold the entry.
                write(&mut writer, Event::Start(tag.borrow()))?;
                raw(&mut writer, &entry(tag.name().as_ref()))?;
                write(
                    &mut writer,
                    Event::End(quick_xml::events::BytesEnd::new(
                        tag.name().as_ref().to_owned(),
                    )),
                )?;
                continue;
            }
            _ => {}
        }
        write(&mut writer, event)?;
    }
    Ok(writer.into_inner())
}

fn manifest(styles: bool, settings: bool) -> String {
    let entry = |listed: bool, path: &str| {
        if listed {
            format!(
                r#"<manifest:file-entry manifest:full-path="{path}" manifest:media-type="text/xml"/>"#
            )
        } else {
            String::new()
        }
    };
    let styles = entry(styles, "styles.xml") + &entry(settings, SETTINGS_PART);
    format!(
        r#"<?xml version="1.0" encoding="UTF-8"?><manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="{ODF_VERSION}"><manifest:file-entry manifest:full-path="/" manifest:media-type="{MIME_TYPE}"/><manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/>{styles}</manifest:manifest>"#
    )
}

/// The version of the format that the manifest of the package declares, which `content.xml` has
/// to state too; `LibreOffice` does not load a package whose `content.xml` states another one.
/// It is [`ODF_VERSION`] when the package has no manifest or the manifest declares none.
fn declared_version(package: &OpaquePackage) -> String {
    let declared = package
        .parts
        .iter()
        .find(|part| part.name == MANIFEST_PART)
        .and_then(|part| manifest_version(&part.bytes));
    declared.unwrap_or_else(|| ODF_VERSION.to_owned())
}

fn manifest_version(manifest: &[u8]) -> Option<String> {
    let mut reader = Reader::from_reader(manifest);
    let mut buffer = Vec::new();
    loop {
        buffer.clear();
        match reader.read_event_into(&mut buffer).ok()? {
            Event::Start(tag) | Event::Empty(tag) => {
                let version = tag
                    .attributes()
                    .flatten()
                    .find(|attribute| attribute.key.local_name().as_ref() == "version")?
                    .normalized_value(XmlVersion::Implicit1_0)
                    .ok()?
                    .into_owned();
                let numbered =
                    |part: &str| !part.is_empty() && part.bytes().all(|b| b.is_ascii_digit());
                return version
                    .split_once('.')
                    .is_some_and(|(major, minor)| numbered(major) && numbered(minor))
                    .then_some(version);
            }
            Event::Eof => return None,
            _ => {}
        }
    }
}

fn write_content<W: Write>(
    destination: &mut W,
    workbook: &Workbook,
    version: &str,
) -> Result<(), Error> {
    let translator = Translator::new(workbook);
    let line_styles = LineStyles::new(workbook);
    let mut out = format!(
        r#"<?xml version="1.0" encoding="UTF-8"?><office:document-content {NAMESPACES} office:version="{version}">"#
    );
    out.push_str("<office:automatic-styles>");
    let _ = write!(
        out,
        r#"<style:style style:name="{HIDDEN_STYLE}" style:family="table"><style:table-properties table:display="false"/></style:style>"#
    );
    out.push_str(&line_styles.elements());
    out.push_str(&cell_styles(workbook));
    out.push_str("</office:automatic-styles><office:body><office:spreadsheet>");
    out.push_str(&calculation_settings(workbook));
    let validations = crate::validation::written(workbook, &|text| translator.body(text))?;
    out.push_str(&validations.definitions);
    let formats = crate::conditional::written(workbook, &|text| translator.body(text))?;
    for (index, sheet) in workbook.sheets().enumerate() {
        out.push_str(r#"<table:table table:name=""#);
        push_attribute(&mut out, sheet.name());
        out.push('"');
        if sheet.visibility() != Visibility::Visible {
            let _ = write!(out, r#" table:style-name="{HIDDEN_STYLE}""#);
        }
        if sheet.is_protected() {
            out.push_str(r#" table:protected="true""#);
        }
        // The names say how a sheet is printed only where the sheet does not.
        let setup = sheet.print_setup();
        let named = |print: &str| {
            workbook
                .names()
                .iter()
                .find(|name| name.scope == Some(index) && name.name == print)
                .map(|name| translator.name(&name.expression).0)
        };
        let ranges = match setup {
            Some(setup) => crate::print_ranges::attribute_of(
                &sheetrs_formula::sheet_name(sheet.name()),
                &setup.areas,
            ),
            None => named(crate::print_ranges::PRINT_AREA)
                .and_then(|expression| crate::print_ranges::attribute(&expression)),
        };
        if let Some(ranges) = ranges {
            out.push_str(r#" table:print-ranges=""#);
            push_attribute(&mut out, &ranges);
            out.push('"');
        }
        out.push('>');
        let (title_columns, title_rows) = match setup {
            Some(setup) => (setup.title_columns, setup.title_rows),
            None => named(crate::print_ranges::PRINT_TITLES).map_or((None, None), |expression| {
                crate::print_ranges::lines(&expression)
            }),
        };
        write_columns(&mut out, sheet, &line_styles, title_columns);
        write_rows(
            destination,
            &mut out,
            sheet,
            &translator,
            &line_styles,
            &validations.sheets[index],
            title_rows,
        )?;
        out.push_str(&names(workbook.names(), Some(index), workbook, &translator));
        out.push_str(&formats[index]);
        out.push_str("</table:table>");
    }
    out.push_str(&linked_tables(workbook));
    out.push_str(&names(workbook.names(), None, workbook, &translator));
    out.push_str(&crate::filter::render(workbook));
    out.push_str("</office:spreadsheet></office:body></office:document-content>");
    destination.write_all(out.as_bytes())?;
    Ok(())
}

/// The hidden tables that keep the cells of the documents that the formulas refer to, one for
/// each sheet, as the office writes them.
fn linked_tables(workbook: &Workbook) -> String {
    let mut out = String::new();
    for (number, cache) in workbook.external_caches() {
        let Some(link) = workbook
            .external_link_numbered(number)
            .and_then(|place| workbook.external_links().get(place))
        else {
            continue;
        };
        for (sheet, cells) in &cache.sheets {
            out.push_str(r#"<table:table table:name=""#);
            push_attribute(
                &mut out,
                &sheetrs_core::linked_sheet_name(&link.target, sheet),
            );
            let _ = write!(
                out,
                r#"" table:print="false" table:style-name="{HIDDEN_STYLE}"><table:table-source xlink:type="simple" xlink:href=""#
            );
            push_attribute(&mut out, &link.target);
            out.push_str(r#"" table:table-name=""#);
            push_attribute(&mut out, sheet);
            out.push_str(r#"" table:mode="copy-results-only"/><table:table-column/>"#);
            linked_rows(&mut out, cells);
            out.push_str("</table:table>");
        }
    }
    out
}

/// The rows of a table that keeps the cells of another document.
fn linked_rows(out: &mut String, cells: &BTreeMap<CellPos, CachedValue>) {
    let gap = |out: &mut String, element: &str, attribute: &str, count: u32| {
        if count > 0 {
            let _ = write!(out, r#"<table:{element} table:{attribute}="{count}""#);
        }
    };
    let (mut row, mut column) = (None, 0);
    for (pos, value) in cells {
        if row != Some(pos.row) {
            let next = row.map_or(0, |row| row + 1);
            if row.is_some() {
                out.push_str("</table:table-row>");
            }
            if pos.row > next {
                gap(out, "table-row", "number-rows-repeated", pos.row - next);
                out.push_str("><table:table-cell/></table:table-row>");
            }
            out.push_str("<table:table-row>");
            (row, column) = (Some(pos.row), 0);
        }
        if pos.col > column {
            gap(
                out,
                "table-cell",
                "number-columns-repeated",
                pos.col - column,
            );
            out.push_str("/>");
        }
        column = pos.col + 1;
        match value {
            CachedValue::Number(number) => {
                let _ = write!(
                    out,
                    r#"<table:table-cell office:value-type="float" office:value="{number}"><text:p>{number}</text:p></table:table-cell>"#
                );
            }
            CachedValue::Text(text) => {
                out.push_str(r#"<table:table-cell office:value-type="string">"#);
                push_paragraphs(out, text);
                out.push_str("</table:table-cell>");
            }
        }
    }
    out.push_str(if row.is_some() {
        "</table:table-row>"
    } else {
        "<table:table-row><table:table-cell/></table:table-row>"
    });
}

/// The element that holds what differs from a new document: the date that serial number zero
/// stands for, and the settings of the calculation.
fn calculation_settings(workbook: &Workbook) -> String {
    let zero = match workbook.date_system() {
        DateSystem::Date1900 => None,
        DateSystem::Date1904 => Some(-24_107),
        DateSystem::Custom { zero } => Some(zero),
    };
    let date = zero.map(|zero| {
        let (year, month, day) = civil_from_days(zero);
        format!("{year:04}-{month:02}-{day:02}")
    });
    crate::calculation::element(workbook.settings(), date.as_deref())
}

/// The year, month and day of the day that is `days` after 1970-01-01.
fn civil_from_days(days: i64) -> (i64, i64, i64) {
    let shifted = days + 719_468;
    let era = shifted.div_euclid(146_097);
    let day_of_era = shifted.rem_euclid(146_097);
    let year_of_era =
        (day_of_era - day_of_era / 1_460 + day_of_era / 36_524 - day_of_era / 146_096) / 365;
    let day_of_year = day_of_era - (365 * year_of_era + year_of_era / 4 - year_of_era / 100);
    let month_index = (5 * day_of_year + 2) / 153;
    let day = day_of_year - (153 * month_index + 2) / 5 + 1;
    let month = if month_index < 10 {
        month_index + 3
    } else {
        month_index - 9
    };
    let year = year_of_era + era * 400 + i64::from(month <= 2);
    (year, month, day)
}

/// The default width of the columns of `sheet`, when it is not the standard width that a column
/// of ODS has without a style.
fn sheet_default_width(sheet: SheetView<'_>) -> Option<Size> {
    sheet
        .default_column_width()
        .filter(|size| *size != Size::STANDARD_COLUMN)
}

/// The attributes of a column that has only the default width `size` of its sheet.
fn default_attrs(size: Size) -> LineAttrs {
    LineAttrs {
        size: Some(size),
        custom: true,
        ..LineAttrs::default()
    }
}

/// `attrs` with the default width of the sheet, `default`, when they have no size of their own.
fn with_default_width(attrs: &LineAttrs, default: Option<Size>) -> Cow<'_, LineAttrs> {
    match (attrs.size, default) {
        (None, Some(size)) => Cow::Owned(LineAttrs {
            size: Some(size),
            custom: true,
            ..attrs.clone()
        }),
        _ => Cow::Borrowed(attrs),
    }
}

/// Writes the columns of `sheet` that have attributes, and the ones before them that have none;
/// those after them too when the last has a cell style, which the office otherwise gives to the
/// rest of the sheet; when the sheet has a default width that is not the standard one, every column of the sheet,
/// those without a width of their own with that width.
fn write_columns(
    out: &mut String,
    sheet: SheetView<'_>,
    styles: &LineStyles,
    header: Option<(u32, u32)>,
) {
    let default = sheet_default_width(sheet);
    let gap = default.map_or_else(String::new, |size| {
        styles.attributes(&default_attrs(size), Axis::Columns)
    });
    let repeated = header;
    let mut header = Header::new("table-header-columns", header);
    let mut write = |out: &mut String, mut from: u32, to: u32, attributes: &str| {
        while from < to {
            let end = header.boundary_after(from).map_or(to, |at| to.min(at));
            header.enter(out, from);
            push_repeated(out, "table-column", "columns", end - from, attributes);
            header.leave(out, end);
            from = end;
        }
    };
    let mut next = 0;
    let mut last_styled = false;
    for (first, last, attrs) in sheet.column_attrs() {
        last_styled = attrs.style.is_some();
        write(out, next, first, &gap);
        let attributes = styles.attributes(&with_default_width(attrs, default), Axis::Columns);
        write(out, first.max(next), last + 1, &attributes);
        next = last + 1;
    }
    if default.is_some() {
        write(out, next, MAX_COLS, &gap);
        next = MAX_COLS;
    }
    // The columns that are repeated are written though they have no attributes.
    if let Some((first, last)) = repeated {
        write(out, next, first, &gap);
        write(out, next.max(first), last + 1, &gap);
        next = next.max(last + 1);
    }
    if last_styled {
        write(out, next, MAX_COLS, &gap);
    }
}

/// The element that holds the rows or columns that each printed page repeats.
struct Header {
    element: &'static str,
    /// The first and last of those lines.
    lines: Option<(u32, u32)>,
}

impl Header {
    fn new(element: &'static str, lines: Option<(u32, u32)>) -> Self {
        Self { element, lines }
    }

    /// Where an element that repeats lines from `line` has to end.
    fn boundary_after(&self, line: u32) -> Option<u32> {
        let (first, last) = self.lines?;
        [first, last + 1].into_iter().find(|at| *at > line)
    }

    /// Opens the element before the line `line` when it is the first.
    fn enter(&mut self, out: &mut String, line: u32) {
        if self.lines.is_some_and(|(first, _)| first == line) {
            let _ = write!(out, "<table:{}>", self.element);
        }
    }

    /// Closes the element when the line before `line` is the last.
    fn leave(&mut self, out: &mut String, line: u32) {
        if self.lines.is_some_and(|(_, last)| last + 1 == line) {
            let _ = write!(out, "</table:{}>", self.element);
        }
    }
}

/// Writes an empty element of a row or column that stands for `count` of them.
fn push_repeated(out: &mut String, element: &str, plural: &str, count: u32, attributes: &str) {
    let _ = write!(out, "<table:{element}{attributes}");
    if count > 1 {
        let _ = write!(out, r#" table:number-{plural}-repeated="{count}""#);
    }
    out.push_str("/>");
}

/// The rows of a sheet that have attributes, with where the writer is in the sheet.
struct RowRuns<'a> {
    runs: Vec<(u32, u32, &'a LineAttrs)>,
    next: u32,
    /// Whether every row holds cells across the sheet, as the office writes them when rows or
    /// columns have a cell style: only the cells of a row take the style of its row or column.
    full: bool,
    header: Header,
}

impl RowRuns<'_> {
    /// The attributes of `row`.
    fn at(&self, row: u32) -> Option<&LineAttrs> {
        let index = self.runs.partition_point(|(_, last, _)| *last < row);
        self.runs
            .get(index)
            .filter(|(first, _, _)| *first <= row)
            .map(|(_, _, attrs)| *attrs)
    }

    /// The cell style of `row`, which each of its cells without one of its own has to name, as
    /// the office does not take the default style that the row names.
    fn style(&self, row: u32) -> Option<u32> {
        self.at(row).and_then(|attrs| attrs.style)
    }

    /// Ends the open row, whose cells are written up to the column `next_col`.
    fn close(&mut self, out: &mut String, next_col: u32, columns: &[(u32, u32, usize)]) {
        let style = self.style(self.next - 1);
        write_marked(out, (next_col, None), columns, self.full, style);
        out.push_str("</table:table-row>");
        self.header.leave(out, self.next);
    }

    /// Starts the row `row`, after the empty ones that precede it.
    fn open(&mut self, out: &mut String, row: u32, styles: &LineStyles, marks: &Bands) {
        self.empty_until(out, row, styles, marks);
        self.header.enter(out, row);
        let attributes = self
            .at(row)
            .map_or_else(String::new, |attrs| styles.attributes(attrs, Axis::Rows));
        let _ = write!(out, "<table:table-row{attributes}>");
        self.next = row + 1;
    }

    /// Writes the empty rows from the next one up to `until`, which are plain where they have no
    /// attributes and repeated where they share them, and hold the cells that name a validation
    /// where the sheet has some.
    fn empty_until(&mut self, out: &mut String, until: u32, styles: &LineStyles, marks: &Bands) {
        while self.next < until {
            let index = self.runs.partition_point(|(_, last, _)| *last < self.next);
            let (end, attributes) = match self.runs.get(index) {
                Some((first, last, attrs)) if *first <= self.next => {
                    ((*last + 1).min(until), styles.attributes(attrs, Axis::Rows))
                }
                other => (
                    other.map_or(until, |(first, _, _)| (*first).min(until)),
                    String::new(),
                ),
            };
            let end = marks
                .boundary_after(self.next)
                .map_or(end, |at| end.min(at));
            let end = self
                .header
                .boundary_after(self.next)
                .map_or(end, |at| end.min(at));
            let count = end - self.next;
            self.header.enter(out, self.next);
            let _ = write!(out, "<table:table-row{attributes}");
            if count > 1 {
                let _ = write!(out, r#" table:number-rows-repeated="{count}""#);
            }
            match marks.at(self.next) {
                Some(band) => {
                    out.push('>');
                    write_marked(
                        out,
                        (0, None),
                        &band.columns,
                        self.full,
                        self.style(self.next),
                    );
                    out.push_str("</table:table-row>");
                }
                None if self.full => {
                    out.push('>');
                    write_marked(out, (0, None), &[], true, self.style(self.next));
                    out.push_str("</table:table-row>");
                }
                None => out.push_str("/>"),
            }
            self.header.leave(out, end);
            self.next = end;
        }
    }
}

/// Writes the cells from column `from` up to column `to` (or on, when there is none) that hold
/// nothing: plain where no validation applies and naming it where one does. Plain cells after the
/// last validation are left out when `to` is `None`, unless `full` says the row holds cells to the
/// last column. Each names the style `style`, when there is one.
fn write_marked(
    out: &mut String,
    (from, to): (u32, Option<u32>),
    columns: &[(u32, u32, usize)],
    full: bool,
    style: Option<u32>,
) {
    let style = style.map_or_else(String::new, |style| {
        format!(r#" table:style-name="ce{style}""#)
    });
    let mut at = from;
    for (first, last, number) in columns {
        if *last < at || to.is_some_and(|to| *first >= to) {
            continue;
        }
        let first = (*first).max(at);
        let last = to.map_or(*last, |to| (*last).min(to - 1));
        if first > at {
            let _ = write!(
                out,
                r#"<table:table-cell{style} table:number-columns-repeated="{}"/>"#,
                first - at
            );
        }
        let _ = write!(
            out,
            r#"<table:table-cell{style} table:content-validation-name="val{number}""#
        );
        if last > first {
            let _ = write!(
                out,
                r#" table:number-columns-repeated="{}""#,
                last - first + 1
            );
        }
        out.push_str("/>");
        at = last + 1;
    }
    // Plain cells to the end of the row are written when the row must have cells all across.
    let to = to.or(full.then_some(MAX_COLS));
    if let Some(to) = to
        && to > at
    {
        let _ = write!(
            out,
            r#"<table:table-cell{style} table:number-columns-repeated="{}"/>"#,
            to - at
        );
    }
}

/// Writes the rows of `sheet`, flushing `out` to `destination` as it grows.
fn write_rows<W: Write>(
    destination: &mut W,
    out: &mut String,
    sheet: SheetView<'_>,
    translator: &Translator,
    styles: &LineStyles,
    marks: &Bands,
    header: Option<(u32, u32)>,
) -> Result<(), Error> {
    let members = sheet.array_members();
    let areas: HashMap<CellPos, (u32, u32)> = sheet
        .array_areas()
        .iter()
        .map(|(first, last)| (*first, (last.col - first.col + 1, last.row - first.row + 1)))
        .collect();
    let full = sheet.row_attrs().any(|(_, _, attrs)| attrs.style.is_some())
        || sheet
            .column_attrs()
            .any(|(_, _, attrs)| attrs.style.is_some());
    let mut rows = RowRuns {
        runs: sheet.row_attrs().collect(),
        next: 0,
        full,
        header: Header::new("table-header-rows", header),
    };
    let mut open_row: Option<u32> = None;
    let mut next_col = 0;
    let mut columns: &[(u32, u32, usize)] = &[];
    let merges = Merges::of(sheet);
    let mut cells = interleave_cells(sheet, &merges.cells).peekable();
    while let Some((pos, cell, style)) = cells.next() {
        if open_row != Some(pos.row) {
            if open_row.is_some() {
                rows.close(out, next_col, columns);
            }
            rows.open(out, pos.row, styles, marks);
            open_row = Some(pos.row);
            next_col = 0;
            columns = marks
                .at(pos.row)
                .map_or(&[], |band| band.columns.as_slice());
        }
        if pos.col > next_col {
            write_marked(
                out,
                (next_col, Some(pos.col)),
                columns,
                false,
                rows.style(pos.row),
            );
        }
        let matrix = areas.get(&pos).copied();
        let validation = validation_at(columns, pos.col);
        // Blank cells of one style next to each other are written once, as are those under one
        // merged area.
        let hidden = merges.covers(pos);
        let row = RowCells {
            sheet,
            members: &members,
            merges: &merges,
            columns,
        };
        let repeat = if (style.is_some() || hidden) && matrix.is_none() && row.may_join(pos, &cell)
        {
            row.take_run(&mut cells, pos, style)
        } else {
            1
        };
        next_col = pos.col + repeat;
        write_cell(
            out,
            sheet,
            translator,
            pos,
            &cell,
            Placement {
                matrix,
                covered: members.contains(&pos),
                span: merges.spans.get(&pos).copied(),
                hidden,
                validation,
                style: style.or_else(|| rows.style(pos.row)),
                repeat,
            },
        )?;
        if out.len() >= FLUSH_BYTES {
            destination.write_all(out.as_bytes())?;
            out.clear();
        }
    }
    if open_row.is_some() {
        rows.close(out, next_col, columns);
    }
    let until = if full {
        MAX_ROWS
    } else {
        rows.runs
            .last()
            .map_or(0, |(_, last, _)| *last + 1)
            .max(marks.end())
    };
    // The rows that are repeated are written though they hold nothing.
    let until = header.map_or(until, |(_, last)| until.max(last + 1));
    rows.empty_until(out, until, styles, marks);
    Ok(())
}

/// What decides whether a cell of a row can be written in one element with others.
struct RowCells<'a> {
    sheet: SheetView<'a>,
    members: &'a HashSet<CellPos>,
    merges: &'a Merges,
    columns: &'a [(u32, u32, usize)],
}

impl RowCells<'_> {
    /// Whether the cell holds nothing that is its own.
    fn may_join(&self, pos: CellPos, cell: &CellView<'_>) -> bool {
        is_blank(cell)
            && self.sheet.note(pos).is_none()
            && validation_at(self.columns, pos.col).is_none()
            && !self.members.contains(&pos)
            && !self.merges.spans.contains_key(&pos)
    }

    /// Takes from `cells` those that follow the one at `pos` and are written with it, and gives
    /// how many cells the element stands for.
    fn take_run<'a>(
        &self,
        cells: &mut Peekable<impl Iterator<Item = (CellPos, CellView<'a>, Option<u32>)>>,
        pos: CellPos,
        style: Option<u32>,
    ) -> u32 {
        let mut repeat = 1;
        while cells
            .next_if(|(next, view, next_style)| {
                *next
                    == CellPos {
                        row: pos.row,
                        col: pos.col + repeat,
                    }
                    && *next_style == style
                    && self.may_join(*next, view)
                    && self.merges.covers(*next) == self.merges.covers(pos)
            })
            .is_some()
        {
            repeat += 1;
        }
        repeat
    }
}

/// The number of the validation that the cells of column `col` name, among the runs `columns`.
fn validation_at(columns: &[(u32, u32, usize)], col: u32) -> Option<usize> {
    columns
        .iter()
        .find(|(first, last, _)| *first <= col && col <= *last)
        .map(|(_, _, number)| *number)
}

/// What the place of a cell says about how it is written.
#[derive(Clone, Copy)]
struct Placement {
    /// The columns and rows of the matrix that the cell starts.
    matrix: Option<(u32, u32)>,
    /// Whether the cell is covered by a matrix that starts elsewhere.
    covered: bool,
    /// The columns and rows of the merged area that the cell starts.
    span: Option<(u32, u32)>,
    /// Whether the cell is inside a merged area that starts elsewhere.
    hidden: bool,
    /// The number of the validation that the cell names.
    validation: Option<usize>,
    /// The cell style of the cell.
    style: Option<u32>,
    /// How many cells of one row, side by side, the element stands for: more than one only for
    /// cells that hold nothing.
    repeat: u32,
}

/// Whether the cell holds neither a value nor a formula.
fn is_blank(cell: &CellView<'_>) -> bool {
    matches!(cell.value, ValueRef::Empty) && cell.formula.is_none()
}

/// The most cells that the merged areas of a sheet are written cell by cell for; over it only
/// their first cells are written, which carry their size.
const MAX_MERGED_CELLS: u64 = 1 << 16;

/// What the merged areas of a sheet ask of its cells.
struct Merges {
    /// The columns and rows of each area, by its first cell.
    spans: HashMap<CellPos, (u32, u32)>,
    /// The cells of the areas, as their rows and columns.
    cells: BTreeSet<(u32, u32)>,
}

impl Merges {
    fn of(sheet: SheetView<'_>) -> Self {
        let areas = sheet.merged_areas();
        let size: u64 = areas
            .iter()
            .map(|(first, last)| {
                u64::from(last.row - first.row + 1) * u64::from(last.col - first.col + 1)
            })
            .sum();
        let cells = areas
            .iter()
            .flat_map(|&(first, last)| {
                let last = if size > MAX_MERGED_CELLS { first } else { last };
                (first.row..=last.row)
                    .flat_map(move |row| (first.col..=last.col).map(move |col| (row, col)))
            })
            .collect();
        let spans = areas
            .iter()
            .map(|(first, last)| (*first, (last.col - first.col + 1, last.row - first.row + 1)))
            .collect();
        Self { spans, cells }
    }

    /// Whether `pos` is inside an area that starts elsewhere.
    fn covers(&self, pos: CellPos) -> bool {
        self.cells.contains(&(pos.row, pos.col)) && !self.spans.contains_key(&pos)
    }
}

/// The cells of a sheet, those that only have a style and those that only have a note, and the
/// cells of `merges`, in the order of the rows.
fn interleave_cells<'a>(
    sheet: SheetView<'a>,
    merges: &'a BTreeSet<(u32, u32)>,
) -> impl Iterator<Item = (CellPos, CellView<'a>, Option<u32>)> + use<'a> {
    let blank = || CellView {
        value: ValueRef::Empty,
        formula: None,
        stale: false,
        from_load: false,
    };
    let mut cells = sheet.cells().peekable();
    let mut styled = sheet.styled_cells().peekable();
    let mut noted = sheet.notes().map(|(pos, _)| pos).peekable();
    let mut under = merges.iter().copied().peekable();
    std::iter::from_fn(move || {
        let key = |pos: CellPos| (pos.row, pos.col);
        let cell = cells.peek().map(|(pos, _)| key(*pos));
        let style = styled.peek().map(|(pos, _)| key(*pos));
        let note = noted.peek().map(|pos| key(*pos));
        let merge = under.peek().copied();
        let (row, col) = [cell, style, note, merge].into_iter().flatten().min()?;
        let at = Some((row, col));
        if merge == at {
            under.next();
        }
        if note == at {
            noted.next();
        }
        let view = if cell == at {
            cells.next().map_or_else(blank, |(_, view)| view)
        } else {
            blank()
        };
        let style = (style == at).then(|| styled.next()).flatten();
        Some((CellPos { row, col }, view, style.map(|(_, style)| style)))
    })
}

/// The note of a cell as the element it is written as, or nothing.
fn annotation(sheet: SheetView<'_>, pos: CellPos) -> String {
    let Some(note) = sheet.note(pos) else {
        return String::new();
    };
    let mut out = String::from("<office:annotation");
    if note.shown {
        out.push_str(r#" office:display="true""#);
    }
    out.push('>');
    for (tag, text) in [("dc:creator", &note.author), ("dc:date", &note.date)] {
        if !text.is_empty() {
            let _ = write!(out, "<{tag}>");
            push_inline(&mut out, text);
            let _ = write!(out, "</{tag}>");
        }
    }
    for paragraph in &note.paragraphs {
        push_paragraphs(&mut out, paragraph);
    }
    out.push_str("</office:annotation>");
    out
}

fn write_cell(
    out: &mut String,
    sheet: SheetView<'_>,
    translator: &Translator,
    pos: CellPos,
    cell: &CellView<'_>,
    placement: Placement,
) -> Result<(), Error> {
    let Placement {
        matrix,
        covered,
        span,
        hidden,
        validation,
        style,
        repeat,
    } = placement;
    let text = match cell.formula {
        None => None,
        Some(FormulaRef::Text(text)) => Some(translator.translated(text, pos, TablePlace::Cell)?),
        Some(FormulaRef::Shared { index }) => {
            let anchor = sheet.shared_anchor(index);
            let anchor_text =
                anchor
                    .and_then(|anchor| sheet.get(anchor))
                    .and_then(|view| match view.formula {
                        Some(FormulaRef::Text(text)) => Some(text),
                        _ => None,
                    });
            match (anchor, anchor_text) {
                (Some(anchor), Some(text)) => Some(translator.shared(text, anchor, pos)?),
                _ => None,
            }
        }
    };
    let text = text.as_deref();
    let value = &cell.value;
    let note = annotation(sheet, pos);
    // The formula of a matrix is in its first cell, and the other cells it covers have none.
    let element = if covered || hidden {
        "table:covered-table-cell"
    } else {
        "table:table-cell"
    };
    let _ = write!(out, "<{element}");
    if let Some(number) = validation.filter(|_| !covered) {
        let _ = write!(out, r#" table:content-validation-name="val{number}""#);
    }
    if let Some(style) = style.filter(|_| !covered) {
        let _ = write!(out, r#" table:style-name="ce{style}""#);
    }
    push_span(out, span);
    if covered {
        // Nothing but the value.
    } else if let Some(text) = text {
        out.push_str(r#" table:formula=""#);
        push_attribute(out, text);
        out.push('"');
        if let Some((columns, rows)) = matrix {
            let _ = write!(
                out,
                r#" table:number-matrix-columns-spanned="{columns}" table:number-matrix-rows-spanned="{rows}""#
            );
        }
    } else if let ValueRef::Error(kind) = value {
        // A constant error is not a value of a cell in ODS: it is the formula that is that error.
        let _ = write!(out, r#" table:formula="of:={}""#, error_text(kind));
    }
    match value {
        ValueRef::Empty => {
            if repeat > 1 {
                let _ = write!(out, r#" table:number-columns-repeated="{repeat}""#);
            }
            close(out, element, &note);
        }
        ValueRef::Number(number) => {
            let _ = write!(
                out,
                r#" office:value-type="float" office:value="{}""#,
                number_text(*number)
            );
            close(out, element, &note);
        }
        ValueRef::Bool(flag) => {
            let _ = write!(
                out,
                r#" office:value-type="boolean" office:boolean-value="{flag}""#
            );
            close(out, element, &note);
        }
        ValueRef::Error(kind) => {
            out.push_str(
                r#" office:value-type="string" office:string-value="" calcext:value-type="error">"#,
            );
            out.push_str(&note);
            out.push_str("<text:p>");
            push_inline(out, error_text(kind));
            let _ = write!(out, "</text:p></{element}>");
        }
        ValueRef::Text(text) => {
            out.push_str(r#" office:value-type="string" calcext:value-type="string">"#);
            out.push_str(&note);
            push_paragraphs(out, text);
            let _ = write!(out, "</{element}>");
        }
    }
    Ok(())
}

/// Writes the size of the merged area that a cell starts.
fn push_span(out: &mut String, span: Option<(u32, u32)>) {
    if let Some((columns, rows)) = span {
        let _ = write!(
            out,
            r#" table:number-columns-spanned="{columns}" table:number-rows-spanned="{rows}""#
        );
    }
}

/// Ends the start tag of a cell that has no text, with its note inside when it has one.
fn close(out: &mut String, element: &str, note: &str) {
    if note.is_empty() {
        out.push_str("/>");
    } else {
        let _ = write!(out, ">{note}</{element}>");
    }
}

/// The text of an error as `LibreOffice` shows it; the codes only it has are shown as `#VALUE!`.
fn error_text(kind: &ErrorKind) -> &str {
    match kind {
        ErrorKind::Other(_) => "#VALUE!",
        known => known.as_text(),
    }
}

/// Whether XML 1.0 allows `character` in a document, which `LibreOffice` does not write otherwise.
fn is_xml_character(character: char) -> bool {
    matches!(
        character,
        '\t' | '\n' | '\r' | '\u{20}'..='\u{D7FF}' | '\u{E000}'..='\u{FFFD}' | '\u{10000}'..='\u{10FFFF}'
    )
}

/// Appends `text` as the content of an element, with the characters that XML does not allow
/// left out.
pub(crate) fn push_inline(out: &mut String, text: &str) {
    for character in text
        .chars()
        .filter(|character| is_xml_character(*character))
    {
        match character {
            '&' => out.push_str("&amp;"),
            '<' => out.push_str("&lt;"),
            '>' => out.push_str("&gt;"),
            other => out.push(other),
        }
    }
}

/// The text of a number as `office:value` holds it: 15 significant digits, in full from `1E-14`
/// up to 2^53 and with an exponent of three digits outside, and `-0` for a negative zero.
fn number_text(number: f64) -> String {
    let Some(found) = sheetrs_io::fifteen_digits(number) else {
        return if number.is_sign_negative() { "-0" } else { "0" }.to_owned();
    };
    // Above 2^53 a whole number is no longer exact, and is written with an exponent.
    let exact = number.abs() < 9_007_199_254_740_992.0;
    if (-14..=15).contains(&found.exponent) && exact {
        found.plain(number)
    } else {
        found.scientific(3)
    }
}

/// Appends `text` as the paragraphs of a cell: a paragraph per line, runs of spaces as
/// `text:s` and tabs as `text:tab`.
fn push_paragraphs(out: &mut String, text: &str) {
    for line in text.split('\n') {
        out.push_str("<text:p>");
        let mut previous_space = true;
        let mut spaces = 0_usize;
        for character in line
            .chars()
            .filter(|character| is_xml_character(*character))
        {
            if character == ' ' && !previous_space {
                out.push(' ');
                previous_space = true;
                continue;
            }
            if character == ' ' {
                spaces += 1;
                continue;
            }
            flush_spaces(out, &mut spaces);
            previous_space = false;
            match character {
                '\t' => out.push_str("<text:tab/>"),
                '&' => out.push_str("&amp;"),
                '<' => out.push_str("&lt;"),
                '>' => out.push_str("&gt;"),
                '\r' => out.push_str("&#13;"),
                other => out.push(other),
            }
        }
        flush_spaces(out, &mut spaces);
        out.push_str("</text:p>");
    }
}

fn flush_spaces(out: &mut String, spaces: &mut usize) {
    match *spaces {
        0 => {}
        1 => out.push_str("<text:s/>"),
        count => {
            let _ = write!(out, r#"<text:s text:c="{count}"/>"#);
        }
    }
    *spaces = 0;
}

pub(crate) fn push_attribute(out: &mut String, text: &str) {
    for character in text
        .chars()
        .filter(|character| is_xml_character(*character))
    {
        match character {
            '&' => out.push_str("&amp;"),
            '<' => out.push_str("&lt;"),
            '>' => out.push_str("&gt;"),
            '"' => out.push_str("&quot;"),
            '\n' => out.push_str("&#10;"),
            '\r' => out.push_str("&#13;"),
            '\t' => out.push_str("&#9;"),
            other => out.push(other),
        }
    }
}

/// The `table:named-expressions` element of the names in `scope`, or nothing when there are none.
/// A name whose expression is the address of a range is a named range; any other is a named
/// expression.
fn names(
    all: &[NamedExpression],
    scope: Option<usize>,
    workbook: &Workbook,
    translator: &Translator,
) -> String {
    let mut out = String::new();
    for name in all.iter().filter(|name| name.scope == scope) {
        let sheet = workbook.sheets().nth(name.base_sheet).map_or_else(
            || "Sheet1".to_owned(),
            |sheet| sheetrs_formula::sheet_name(sheet.name()),
        );
        let mut element = String::new();
        let (expression, is_range) = translator.name(&name.expression);
        let kind = if is_range {
            "table:named-range"
        } else {
            "table:named-expression"
        };
        let attribute = if kind == "table:named-range" {
            "table:cell-range-address"
        } else {
            "table:expression"
        };
        let _ = write!(element, r#"<{kind} table:name=""#);
        push_attribute(&mut element, &name.name);
        element.push_str(r#"" table:base-cell-address=""#);
        let absolute = |index| AxisRef {
            index,
            absolute: true,
        };
        let cell = CellRef {
            col: absolute(name.base.col),
            row: absolute(name.base.row),
        };
        let base = format!("${sheet}.{}", cell.to_a1());
        push_attribute(&mut element, &base);
        let _ = write!(element, r#"" {attribute}=""#);
        push_attribute(&mut element, &expression);
        element.push_str(r#""/>"#);
        out.push_str(&element);
    }
    if out.is_empty() {
        out
    } else {
        format!("<table:named-expressions>{out}</table:named-expressions>")
    }
}
