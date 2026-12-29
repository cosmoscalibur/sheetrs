//! Writer of workbooks as XLSX packages.
//!
//! A workbook is written as `LibreOffice` writes it: numbers with 15 significant digits, text
//! in a shared string table and every sheet with its cells in row order. What the model does not
//! hold (styles, number formats, macros, external links) is not written.

mod added;
mod conditional;
mod derived;
mod long_names;
mod number;
mod tables;
mod text;

pub(crate) use derived::written_code;

use std::borrow::Cow;
use std::collections::{BTreeMap, HashMap, HashSet};
use std::fmt::Write as _;
use std::io::{Seek, Write};

use sheetrs_core::{
    AxisRef, CellPos, CellRef, CellView, DateSystem, ErrorKind, FormulaGrammar, FormulaRef,
    LineAttrs, NamedExpression, OpaquePackage, PackageFormat, SheetOpaque, SheetView, ValueRef,
    Visibility, Workbook, uppercase_name,
};
use sheetrs_formula::Dialect;
use sheetrs_formula::ast::Expr;
use zip::CompressionMethod;
use zip::write::{SimpleFileOptions, ZipWriter};

use crate::Error;
use crate::columns;
use number::number_text;
use text::push_text;

const MAIN_NAMESPACE: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const RELATIONSHIPS_NAMESPACE: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const FLUSH_BYTES: usize = 1 << 16;

/// Refuses a workbook that cannot be written without saying so.
fn check_writable(workbook: &Workbook) -> Result<(), Error> {
    if workbook.formula_grammar() == FormulaGrammar::Native && !workbook.names().is_empty() {
        return Err(Error::Unsupported(
            "a name is not in a grammar that is read".to_owned(),
        ));
    }
    if let Some(issue) = workbook.default_font_issue()
        && workbook
            .opaque()
            .is_some_and(|package| package.format == PackageFormat::Xlsx)
        && workbook.has_column_sizes(false)
    {
        return Err(Error::Unsupported(format!(
            "the sizes of the columns count with a default font that was not applied: {issue}"
        )));
    }
    if let Some(reason) = workbook.uncarried() {
        return Err(Error::Unsupported(format!(
            "the package the workbook was read from is not carried with it: {reason}"
        )));
    }
    Ok(())
}

/// Writes `workbook` to `destination` as an XLSX package.
///
/// A workbook read from an XLSX package is written back into it: the entries the model does not
/// interpret, and the parts of the workbook and of each sheet around its cells, are copied as
/// they were read. Any other workbook gets the minimal parts of a package.
///
/// # Errors
///
/// [`Error::Unsupported`] when the workbook has formulas that are not in the grammar of XLSX;
/// [`Error::Zip`] or [`Error::Io`] when the package cannot be written. A sheet that has no part
/// in the package, because it was added after the package was read, gets one. A sheet name of
/// more than 31 UTF-16 units is cut, and of the date system XLSX says only whether it counts
/// from 1904.
pub fn write<W: Write + Seek>(workbook: &Workbook, destination: W) -> Result<(), Error> {
    check_writable(workbook)?;
    let cut = long_names::with_cut_names(workbook);
    let workbook: &Workbook = &cut;
    let package = workbook
        .opaque()
        .filter(|package| package.format == PackageFormat::Xlsx);
    let mut archive = ZipWriter::new(destination);
    let options = SimpleFileOptions::default().compression_method(CompressionMethod::Deflated);
    let mut strings = StringTable::default();
    let translator = Translator::new(workbook);
    if let Some(package) = package {
        write_package(&mut archive, workbook, package, &translator, &mut strings)?;
    } else {
        let sheets = workbook.sheets().len();
        part(
            &mut archive,
            options,
            "[Content_Types].xml",
            &content_types(sheets, &tables::content_types(workbook)),
        )?;
        part(&mut archive, options, "_rels/.rels", &root_relationships())?;
        part(
            &mut archive,
            options,
            "xl/workbook.xml",
            &workbook_part(workbook, &translator),
        )?;
        part(
            &mut archive,
            options,
            "xl/_rels/workbook.xml.rels",
            &workbook_relationships(sheets),
        )?;
        let mut rules = conditional::Rules::new(workbook);
        part(
            &mut archive,
            options,
            "xl/styles.xml",
            &crate::styles::part_of(workbook, &rules.styles),
        )?;
        for (index, sheet) in workbook.sheets().enumerate() {
            archive.start_file(format!("xl/worksheets/sheet{}.xml", index + 1), options)?;
            write_sheet(
                &mut archive,
                sheet,
                &translator,
                &mut strings,
                None,
                CellFormats {
                    count: workbook.cell_styles().len().max(1),
                    merged: None,
                },
                Some(&mut rules),
            )?;
        }
        tables::write_parts(&mut archive, options, workbook)?;
        part(
            &mut archive,
            options,
            "xl/sharedStrings.xml",
            &strings.part(),
        )?;
    }
    archive.finish()?;
    Ok(())
}

/// Writes the parts of `package`, which `workbook` was read from, with what the model changes.
fn write_package<W: Write + Seek>(
    archive: &mut ZipWriter<W>,
    workbook: &Workbook,
    package: &OpaquePackage,
    translator: &Translator,
    strings: &mut StringTable,
) -> Result<(), Error> {
    let options = SimpleFileOptions::default().compression_method(CompressionMethod::Deflated);
    // The content types come first, where readers look for them.
    let layout = added::Layout::new(workbook, package);
    let mut parts: Vec<_> = package.parts.iter().collect();
    parts.sort_by_key(|part| part.name != "[Content_Types].xml");
    // The cells of merged ranges take formats that the styles part must have before the
    // sheets are written.
    let (styles, merged) = package
        .parts
        .iter()
        .find(|part| part.name == "xl/styles.xml")
        .and_then(|part| std::str::from_utf8(&part.bytes).ok())
        .map_or_else(Default::default, |xml| derived::styles_part(xml, workbook));
    for part in parts.into_iter().filter(|part| layout.keeps(&part.name)) {
        archive.start_file(layout.named(&part.name).as_ref(), options)?;
        let bytes = layout.patch(part)?;
        let rewritten = match part.name.as_str() {
            "docProps/app.xml" => added::without_titles(&bytes),
            "xl/styles.xml" => styles.clone(),
            _ => None,
        };
        match rewritten {
            Some(text) => archive.write_all(text.as_bytes())?,
            None => archive.write_all(&bytes)?,
        }
    }
    part(
        archive,
        options,
        "xl/workbook.xml",
        &framed_workbook(workbook, package, &layout, translator),
    )?;
    let unframed = SheetOpaque::default();
    for (index, (sheet, slot)) in workbook.sheets().zip(&layout.slots).enumerate() {
        archive.start_file(slot.part.as_str(), options)?;
        let inline = package.shared_strings.is_none();
        write_sheet(
            archive,
            sheet,
            translator,
            strings,
            Some((slot.opaque.unwrap_or(&unframed), inline)),
            CellFormats {
                count: usize::MAX,
                merged: merged.get(index),
            },
            None,
        )?;
    }
    if let Some(path) = &package.shared_strings {
        part(archive, options, path, &strings.part())?;
    }
    Ok(())
}

/// The workbook part of a package: its own text around the list of sheets, which comes from
/// the model.
fn framed_workbook(
    workbook: &Workbook,
    package: &OpaquePackage,
    layout: &added::Layout<'_>,
    translator: &Translator,
) -> String {
    let head = String::from_utf8_lossy(&package.frame.head);
    let mut out = added::head_with_active_sheet(&head, workbook);
    if package.date_system != workbook.date_system() {
        let from_1904 = workbook.date_system() == DateSystem::Date1904;
        out = added::head_with_date_system(&out, from_1904);
    }
    out.push_str("<sheets>");
    for (sheet, slot) in workbook.sheets().zip(&layout.slots) {
        let state = match sheet.visibility() {
            Visibility::Visible => "",
            // `LibreOffice` has no sheet that cannot be shown again: it writes it as hidden.
            Visibility::Hidden | Visibility::VeryHidden => r#" state="hidden""#,
        };
        out.push_str(r#"<sheet name=""#);
        push_text(&mut out, sheet.name());
        let _ = write!(out, r#""{state}"#);
        if !slot.entry.is_empty() {
            out.push(' ');
            out.push_str(&slot.entry);
        }
        out.push_str("/>");
    }
    out.push_str("</sheets>");
    let tail = String::from_utf8_lossy(&package.frame.tail);
    // The element of the settings of the calculation is kept as it was while they are as read.
    let keep = crate::calc::unchanged(&tail, workbook.settings());
    let tail = if keep {
        tail.into_owned()
    } else {
        crate::calc::without_element(&tail)
    };
    out.push_str(&with_defined_names(
        keep,
        &tail,
        workbook,
        &added::filter_names(workbook),
        translator,
    ));
    out
}

/// The tail of the workbook part with its `definedNames` element, which is added when there is
/// none, written from the names of the model and the `filters`, those of the automatic filters.
fn with_defined_names(
    keep_calculation: bool,
    tail: &str,
    workbook: &Workbook,
    filters: &[String],
    translator: &Translator,
) -> String {
    let element = format!(
        "{}{}",
        defined_names_element(workbook, filters, translator),
        if keep_calculation {
            String::new()
        } else {
            crate::calc::element(workbook.settings())
        }
    );
    if let Some(start) = tail.find("<definedNames") {
        let end = if tail.get(start..).is_some_and(|rest| {
            rest.find('>')
                .is_some_and(|close| rest.as_bytes().get(close - 1) == Some(&b'/'))
        }) {
            tail.get(start..)
                .and_then(|rest| rest.find("/>"))
                .map(|at| start + at + 2)
        } else {
            tail.find("</definedNames>")
                .map(|at| at + "</definedNames>".len())
        };
        if let Some(end) = end {
            return format!(
                "{}{element}{}",
                tail.get(..start).unwrap_or_default(),
                tail.get(end..).unwrap_or_default()
            );
        }
        return tail.to_owned();
    }
    // The element goes after the external references and the function groups, where the schema
    // puts it.
    let at = ["</externalReferences>", "</functionGroups>"]
        .iter()
        .filter_map(|end| tail.find(end).map(|at| at + end.len()))
        .max()
        .unwrap_or(0);
    format!(
        "{}{element}{}",
        tail.get(..at).unwrap_or_default(),
        tail.get(at..).unwrap_or_default()
    )
}

/// The `definedName` elements of the print ranges and repeated lines that the sheets hold.
fn printed_names(workbook: &Workbook) -> String {
    let mut out = String::new();
    for (index, sheet) in workbook.sheets().enumerate() {
        let Some(setup) = sheet.print_setup() else {
            continue;
        };
        let written = sheetrs_formula::sheet_name(sheet.name());
        let cell = |pos: CellPos| {
            let absolute = |index| AxisRef {
                index,
                absolute: true,
            };
            CellRef {
                col: absolute(pos.col),
                row: absolute(pos.row),
            }
            .to_a1()
        };
        let areas: Vec<String> = setup
            .areas
            .iter()
            .map(|(first, last)| format!("{written}!{}:{}", cell(*first), cell(*last)))
            .collect();
        let columns = setup.title_columns.map(|(first, last)| {
            let letters = |col| {
                cell(CellPos { row: 0, col })
                    .trim_end_matches("$1")
                    .to_owned()
            };
            format!("{written}!{}:{}", letters(first), letters(last))
        });
        let rows = setup
            .title_rows
            .map(|(first, last)| format!("{written}!${}:${}", first + 1, last + 1));
        let titles: Vec<String> = columns.into_iter().chain(rows).collect();
        for (built_in, ranges) in [("_xlnm.Print_Area", areas), ("_xlnm.Print_Titles", titles)] {
            if ranges.is_empty() {
                continue;
            }
            let _ = write!(
                out,
                r#"<definedName name="{built_in}" localSheetId="{index}">"#
            );
            push_text(&mut out, &ranges.join(","));
            out.push_str("</definedName>");
        }
    }
    out
}

/// The `definedNames` element, or nothing when there are no names.
fn defined_names_element(
    workbook: &Workbook,
    filters: &[String],
    translator: &Translator,
) -> String {
    let printed = printed_names(workbook);
    if workbook.names().is_empty() && filters.is_empty() && printed.is_empty() {
        return String::new();
    }
    let mut out = String::from("<definedNames>");
    // A sheet that says how it is printed replaces the names that do.
    let replaced = |name: &NamedExpression, scope: Option<usize>| {
        matches!(
            name.name.as_str(),
            "Excel_BuiltIn_Print_Area" | "Excel_BuiltIn_Print_Titles"
        ) && scope.is_some_and(|scope| {
            workbook
                .sheets()
                .nth(scope)
                .is_some_and(|sheet| sheet.print_setup().is_some())
        })
    };
    // A name of the workbook that begins with a reference without a sheet, or with a lost one of a
    // sheet, is written once for each sheet that has no name of its own for it; any other expression names the sheet of the name,
    // or the first.
    let has_own = |name: &NamedExpression, sheet: usize| {
        workbook.names().iter().any(|other| {
            other.scope == Some(sheet) && sheetrs_core::is_same_name(&other.name, &name.name)
        })
    };
    let written = workbook.names().iter().flat_map(|name| {
        let every_sheet = name.scope.is_none() && translator.starts_at_a_place(&name.expression);
        let scopes: Vec<Option<usize>> = if every_sheet {
            (0..translator.sheets.len())
                .filter(|sheet| !has_own(name, *sheet))
                .map(Some)
                .collect()
        } else {
            vec![name.scope]
        };
        scopes.into_iter().map(move |scope| (name, scope))
    });
    for (name, scope) in written.filter(|(name, scope)| !replaced(name, *scope)) {
        out.push_str(r#"<definedName name=""#);
        match name
            .name
            .strip_prefix("Excel_BuiltIn_")
            .filter(|rest| crate::names::BUILT_IN_NAMES.contains(rest))
        {
            Some(rest) => {
                out.push_str("_xlnm.");
                push_text(&mut out, rest);
            }
            None => push_text(&mut out, &sheetrs_formula::written_name(&name.name)),
        }
        out.push('"');
        if let Some(scope) = scope {
            let _ = write!(out, r#" localSheetId="{scope}""#);
        }
        if name.hidden {
            out.push_str(r#" hidden="1""#);
        }
        out.push('>');
        let sheet = scope.or(Some(0));
        push_text(
            &mut out,
            &translator.name(&name.expression, name.base, sheet),
        );
        out.push_str("</definedName>");
    }
    out.push_str(&printed);
    for element in filters {
        out.push_str(element);
    }
    out.push_str("</definedNames>");
    out
}

fn part<W: Write + Seek>(
    archive: &mut ZipWriter<W>,
    options: SimpleFileOptions,
    name: &str,
    content: &str,
) -> Result<(), Error> {
    archive.start_file(name, options)?;
    archive.write_all(content.as_bytes())?;
    Ok(())
}

fn content_types(sheets: usize, tables: &str) -> String {
    let mut out = String::from(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/><Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>"#,
    );
    for number in 1..=sheets {
        let _ = write!(
            out,
            r#"<Override PartName="/xl/worksheets/sheet{number}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>"#
        );
    }
    out.push_str(tables);
    out.push_str("</Types>");
    out
}

fn root_relationships() -> String {
    format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{RELATIONSHIPS_NAMESPACE}/officeDocument" Target="xl/workbook.xml"/></Relationships>"#
    )
}

fn workbook_relationships(sheets: usize) -> String {
    let mut out = String::from(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">"#,
    );
    for number in 1..=sheets {
        let _ = write!(
            out,
            r#"<Relationship Id="rId{number}" Type="{RELATIONSHIPS_NAMESPACE}/worksheet" Target="worksheets/sheet{number}.xml"/>"#
        );
    }
    let _ = write!(
        out,
        r#"<Relationship Id="rId{}" Type="{RELATIONSHIPS_NAMESPACE}/styles" Target="styles.xml"/><Relationship Id="rId{}" Type="{RELATIONSHIPS_NAMESPACE}/sharedStrings" Target="sharedStrings.xml"/></Relationships>"#,
        sheets + 1,
        sheets + 2
    );
    out
}

/// The workbook part: the date system, the sheet the workbook opens on, and the sheets.
fn workbook_part(workbook: &Workbook, translator: &Translator) -> String {
    let mut out = format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="{MAIN_NAMESPACE}" xmlns:r="{RELATIONSHIPS_NAMESPACE}">"#
    );
    if workbook.date_system() == DateSystem::Date1904 {
        out.push_str(r#"<workbookPr date1904="true"/>"#);
    }
    let active = workbook.active_sheet();
    let _ = write!(
        out,
        r#"<bookViews><workbookView activeTab="{active}"/></bookViews><sheets>"#
    );
    for (index, sheet) in workbook.sheets().enumerate() {
        let number = index + 1;
        let state = match sheet.visibility() {
            Visibility::Visible => "",
            // `LibreOffice` has no sheet that cannot be shown again: it writes it as hidden.
            Visibility::Hidden | Visibility::VeryHidden => r#" state="hidden""#,
        };
        out.push_str(r#"<sheet name=""#);
        push_text(&mut out, sheet.name());
        let _ = write!(out, r#"" sheetId="{number}"{state} r:id="rId{number}"/>"#);
    }
    out.push_str("</sheets>");
    out.push_str(&defined_names_element(workbook, &[], translator));
    out.push_str(&crate::calc::element(workbook.settings()));
    out.push_str("</workbook>");
    out
}

/// The strings of the cells, in the order they were first written: text, and strings that
/// have formatting, which are kept as their package writes them.
#[derive(Default)]
struct StringTable {
    index: HashMap<(bool, String), usize>,
    order: Vec<(bool, String)>,
}

impl StringTable {
    fn number_of(&mut self, text: &str) -> usize {
        self.number(false, text)
    }

    fn number_of_formatted(&mut self, formatted: &str) -> usize {
        self.number(true, formatted)
    }

    fn number(&mut self, formatted: bool, text: &str) -> usize {
        let key = (formatted, text.to_owned());
        if let Some(found) = self.index.get(&key) {
            return *found;
        }
        let number = self.order.len();
        self.index.insert(key.clone(), number);
        self.order.push(key);
        number
    }

    fn part(&self) -> String {
        let mut out = format!(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><sst xmlns="{MAIN_NAMESPACE}" count="{0}" uniqueCount="{0}">"#,
            self.order.len()
        );
        for (formatted, text) in &self.order {
            if *formatted {
                out.push_str(text);
            } else {
                out.push_str(r#"<si><t xml:space="preserve">"#);
                push_text(&mut out, text);
                out.push_str("</t></si>");
            }
        }
        out.push_str("</sst>");
        out
    }
}

/// The letters of column `col`, counted from zero.
fn column_letters(col: u32) -> String {
    let mut letters = Vec::new();
    let mut rest = col + 1;
    while rest > 0 {
        let digit = u8::try_from((rest - 1) % 26).unwrap_or(0);
        letters.push(b'A' + digit);
        rest = (rest - 1) / 26;
    }
    letters.reverse();
    String::from_utf8_lossy(&letters).into_owned()
}

fn address(pos: CellPos) -> String {
    format!("{}{}", column_letters(pos.col), pos.row + 1)
}

/// The prefix of a formula in ODS.
const ODS_PREFIX: &str = "of:=";

/// The formula the cells of a shared group move from.
struct SharedBase<'a> {
    anchor: CellPos,
    text: &'a str,
    /// The text as it is loaded; `None` when it is not read.
    parsed: Option<Expr>,
}

/// Reads the anchor of each shared group of `sheet` once, for all the cells of the group.
fn shared_bases<'a>(sheet: SheetView<'a>, translator: &Translator) -> HashMap<u32, SharedBase<'a>> {
    let mut bases = HashMap::new();
    for (_, cell) in sheet.cells() {
        let Some(FormulaRef::Shared { index }) = cell.formula else {
            continue;
        };
        if bases.contains_key(&index) {
            continue;
        }
        let Some(anchor) = sheet.shared_anchor(index) else {
            continue;
        };
        if let Some(FormulaRef::Text(text)) = sheet.get(anchor).and_then(|view| view.formula) {
            let parsed = translator.parsed(text);
            bases.insert(
                index,
                SharedBase {
                    anchor,
                    text,
                    parsed,
                },
            );
        }
    }
    bases
}

/// How a sheet of a package is written: its own part around the cells, and whether text goes
/// inline because the package has no shared strings.
type Framing<'a> = Option<(&'a SheetOpaque, bool)>;

/// The cell formats that a sheet is written with.
#[derive(Clone, Copy)]
struct CellFormats<'a> {
    /// The formats of the styles part: a cell of the model past them is written without one.
    count: usize,
    /// Those that the cells of merged ranges take in place of theirs.
    merged: Option<&'a BTreeMap<CellPos, u32>>,
}

/// Writes the formulas of a workbook in the grammar of XLSX, whichever grammar they are in.
struct Translator {
    from: FormulaGrammar,
    /// The names the workbook defines, which stand in the place of a reference with their spelling.
    names: Vec<String>,
    sheets: Vec<String>,
    /// The names that are written otherwise than they are called, in upper case, with what is
    /// written; see [`sheetrs_formula::exported_name`].
    exported: Vec<(String, String)>,
    /// The twips of the digit of the default font of the styles the package has: the one the
    /// package read had, or Calibri 11 of the styles the writer builds.
    digit: f64,
    /// Whether the styles are those the writer builds, not those of an XLSX package that was read.
    built: bool,
}

impl Translator {
    fn new(workbook: &Workbook) -> Self {
        let kept = workbook
            .opaque()
            .is_some_and(|package| package.format == PackageFormat::Xlsx);
        let exported = workbook
            .names()
            .iter()
            .filter(|name| !name.name.starts_with("Excel_BuiltIn_"))
            .filter_map(|name| {
                let written = sheetrs_formula::written_name(&name.name);
                (written != name.name).then(|| (uppercase_name(&name.name), written.into_owned()))
            })
            .collect();
        Self {
            exported,
            digit: if kept {
                workbook.digit_twips()
            } else {
                sheetrs_core::digit_twips("Calibri", 11.0).expect("Calibri 11 is measured")
            },
            built: !kept,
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

    /// Whether the expression of a name is written once for each sheet: see
    /// [`sheetrs_formula::starts_with_reference_without_sheet`].
    fn starts_at_a_place(&self, expression: &str) -> bool {
        let sheets: Vec<&str> = self.sheets.iter().map(String::as_str).collect();
        let context = sheetrs_formula::Context {
            names: &[],
            sheets: Some(&sheets),
        };
        let translated = matches!(self.from, FormulaGrammar::OpenFormula).then(|| {
            sheetrs_formula::translate_name(
                expression,
                sheetrs_formula::Dialect::OpenFormula,
                sheetrs_formula::Dialect::Ooxml,
                context,
            )
            .text
        });
        sheetrs_formula::starts_with_reference_without_sheet(
            translated.as_deref().unwrap_or(expression),
            context,
        )
    }

    /// The expression of a name, in the grammar of XLSX, as `LibreOffice` saves it.
    fn name(&self, expression: &str, base: CellPos, sheet: Option<usize>) -> String {
        let sheet = sheet.and_then(|at| self.sheets.get(at)).map(String::as_str);
        let names: Vec<&str> = self.names.iter().map(String::as_str).collect();
        let sheets: Vec<&str> = self.sheets.iter().map(String::as_str).collect();
        let context = sheetrs_formula::Context {
            names: &names,
            sheets: Some(&sheets),
        };
        match self.from {
            FormulaGrammar::OpenFormula => {
                let text = sheetrs_formula::translate_name(
                    expression,
                    sheetrs_formula::Dialect::OpenFormula,
                    sheetrs_formula::Dialect::Ooxml,
                    context,
                )
                .text;
                let saved = sheetrs_formula::saved_ooxml_name(&text, base, sheet, context);
                self.with_exported_names(saved).into_owned()
            }
            _ => self
                .with_exported_names(sheetrs_formula::saved_ooxml_name(
                    expression, base, sheet, context,
                ))
                .into_owned(),
        }
    }

    /// The body of a formula of a data validation, in the grammar of XLSX.
    fn validation_formula(&self, body: &str) -> Result<String, Error> {
        if body.is_empty() {
            return Ok(String::new());
        }
        match self.from {
            FormulaGrammar::OpenFormula => self.text(&format!("of:={body}")).map(Cow::into_owned),
            FormulaGrammar::Ooxml => {
                let names: Vec<&str> = self.names.iter().map(String::as_str).collect();
                let sheets: Vec<&str> = self.sheets.iter().map(String::as_str).collect();
                let context = sheetrs_formula::Context {
                    names: &names,
                    sheets: Some(&sheets),
                };
                let saved = sheetrs_formula::saved_ooxml(body, context);
                Ok(self.with_exported_names(saved).into_owned())
            }
            FormulaGrammar::Native => Err(Error::Unsupported(
                "a formula is not in the grammar of XLSX".to_owned(),
            )),
        }
    }

    /// `text`, a formula in the grammar of XLSX, with the names that it reads as they are
    /// written. A text that cannot be read stays as it is, as `LibreOffice` keeps it.
    fn with_exported_names<'a>(&self, text: Cow<'a, str>) -> Cow<'a, str> {
        if self.exported.is_empty() {
            return text;
        }
        let folded = uppercase_name(&text);
        if !self.exported.iter().any(|(name, _)| folded.contains(name)) {
            return text;
        }
        let names: Vec<&str> = self.names.iter().map(String::as_str).collect();
        let sheets: Vec<&str> = self.sheets.iter().map(String::as_str).collect();
        let context = sheetrs_formula::Context {
            names: &names,
            sheets: Some(&sheets),
        };
        match sheetrs_formula::rename_names(&text, context, &self.exported) {
            Some(renamed) => Cow::Owned(renamed),
            None => text,
        }
    }

    /// The dialect the formulas of the workbook are in, and the body of `text` in it.
    fn body<'a>(&self, text: &'a str) -> (Dialect, &'a str) {
        match self.from {
            FormulaGrammar::OpenFormula => (
                Dialect::OpenFormula,
                text.strip_prefix(ODS_PREFIX).unwrap_or(text),
            ),
            _ => (Dialect::Ooxml, text),
        }
    }

    fn parsed(&self, text: &str) -> Option<Expr> {
        let names: Vec<&str> = self.names.iter().map(String::as_str).collect();
        let sheets: Vec<&str> = self.sheets.iter().map(String::as_str).collect();
        let context = sheetrs_formula::Context {
            names: &names,
            sheets: Some(&sheets),
        };
        let (dialect, body) = self.body(text);
        sheetrs_formula::parse_as_loaded(body, dialect, context).ok()
    }

    /// The formula of the cell at `at` of the group of `base`, written as its own text: the
    /// office saves no shared formulas, and can calculate again on load the cells that are in one.
    fn member(&self, base: &SharedBase<'_>, at: CellPos) -> Result<String, Error> {
        let rows = i64::from(at.row) - i64::from(base.anchor.row);
        let columns = i64::from(at.col) - i64::from(base.anchor.col);
        let (dialect, _) = self.body(base.text);
        let moved = if let Some(parsed) = &base.parsed {
            let printed =
                sheetrs_formula::print(&sheetrs_formula::shift(parsed, rows, columns), dialect);
            match dialect {
                Dialect::Ooxml => printed,
                Dialect::OpenFormula => format!("{ODS_PREFIX}{printed}"),
            }
        } else {
            // The office moves the references that it reads in a text that it does not.
            let names: Vec<&str> = self.names.iter().map(String::as_str).collect();
            let sheets: Vec<&str> = self.sheets.iter().map(String::as_str).collect();
            let context = sheetrs_formula::Context {
                names: &names,
                sheets: Some(&sheets),
            };
            sheetrs_formula::rewrite_references(base.text, dialect, context, &|reference| {
                sheetrs_formula::shift(reference, rows, columns)
            })
            .unwrap_or_else(|| base.text.to_owned())
        };
        let rewritten = match self.text(&moved)? {
            Cow::Owned(rewritten) => Some(rewritten),
            Cow::Borrowed(_) => None,
        };
        Ok(rewritten.unwrap_or(moved))
    }

    fn text<'a>(&self, text: &'a str) -> Result<Cow<'a, str>, Error> {
        self.translated(text)
            .map(|translated| self.with_exported_names(translated))
    }

    fn translated<'a>(&self, text: &'a str) -> Result<Cow<'a, str>, Error> {
        let names: Vec<&str> = self.names.iter().map(String::as_str).collect();
        let sheets: Vec<&str> = self.sheets.iter().map(String::as_str).collect();
        let context = sheetrs_formula::Context {
            names: &names,
            sheets: Some(&sheets),
        };
        match self.from {
            FormulaGrammar::Ooxml => Ok(sheetrs_formula::saved_ooxml(text, context)),
            FormulaGrammar::OpenFormula => sheetrs_formula::translate(
                text,
                sheetrs_formula::Dialect::OpenFormula,
                sheetrs_formula::Dialect::Ooxml,
                context,
            )
            .map(|translated| {
                Cow::Owned(sheetrs_formula::saved_ooxml(&translated, context).into_owned())
            })
            .map_err(|_| {
                Error::Unsupported("a formula is in a grammar that is not read".to_owned())
            }),
            FormulaGrammar::Native => Err(Error::Unsupported(
                "a formula is not in the grammar of XLSX".to_owned(),
            )),
        }
    }
}

/// What writing the cells of one sheet needs to know about it.
struct CellContext<'a> {
    translator: &'a Translator,
    sheet: SheetView<'a>,
    shared: HashMap<u32, SharedBase<'a>>,
    /// The cells inside an array formula that hold the text it filled them with: the formula
    /// of the array covers them, so they are written without one.
    array_members: HashSet<CellPos>,
    inline: bool,
}

/// Writes the part of `sheet`, with the text of its cells numbered in `strings`.
fn write_sheet<W: Write>(
    destination: &mut W,
    sheet: SheetView<'_>,
    translator: &Translator,
    strings: &mut StringTable,
    framing: Framing<'_>,
    formats: CellFormats<'_>,
    rules: Option<&mut conditional::Rules<'_>>,
) -> Result<(), Error> {
    let context = CellContext {
        sheet,
        shared: if sheet.has_shared_groups() {
            shared_bases(sheet, translator)
        } else {
            HashMap::new()
        },
        array_members: sheet.array_members(),
        translator,
        inline: framing.is_some_and(|(_, inline)| inline),
    };
    let mut out = sheet_head(sheet, framing, translator.digit, translator.built);
    out.push_str("<sheetData>");
    let framed = framing.is_some();
    let mut cells = sheet.cells().peekable();
    let styled = sheet
        .styled_cells()
        .filter(|(_, style)| usize::try_from(*style).is_ok_and(|style| style < formats.count));
    let mut styled = overlaid(styled, formats.merged).peekable();
    let mut attributes = RowAttributes::new(sheet.row_attrs().collect());
    loop {
        let styled_row = styled.peek().map(|(pos, _)| pos.row);
        let cell_row = cells.peek().map(|(pos, _)| pos.row);
        let Some(row) = [cell_row, styled_row, attributes.next_row()]
            .into_iter()
            .flatten()
            .min()
        else {
            break;
        };
        let _ = write!(out, r#"<row r="{}""#, row + 1);
        if let Some(attrs) = attributes.take(row) {
            write_row_attributes(&mut out, attrs, framed);
        }
        out.push('>');
        loop {
            let next_cell = cells
                .peek()
                .filter(|(pos, _)| pos.row == row)
                .map(|(pos, _)| pos.col);
            let next_style = styled
                .peek()
                .filter(|(pos, _)| pos.row == row)
                .map(|(pos, _)| pos.col);
            let col = match (next_cell, next_style) {
                (None, None) => break,
                (Some(col), None) | (None, Some(col)) => col,
                (Some(a), Some(b)) => a.min(b),
            };
            let cell = if next_cell == Some(col) {
                cells.next().map(|(_, cell)| cell)
            } else {
                None
            };
            let style = if next_style == Some(col) {
                styled.next().map(|(_, style)| style)
            } else {
                None
            };
            write_cell(
                &mut out,
                &context,
                strings,
                CellPos { row, col },
                cell.as_ref(),
                style,
            )?;
            if out.len() >= FLUSH_BYTES {
                destination.write_all(out.as_bytes())?;
                out.clear();
            }
        }
        out.push_str("</row>");
    }
    out.push_str("</sheetData>");
    push_sheet_tail(&mut out, sheet, translator, framing, rules)?;
    destination.write_all(out.as_bytes())?;
    Ok(())
}

/// The `styled` cells, in row order, with the styles of `over` in place of theirs and added.
fn overlaid<'a>(
    styled: impl Iterator<Item = (CellPos, u32)> + 'a,
    over: Option<&'a BTreeMap<CellPos, u32>>,
) -> impl Iterator<Item = (CellPos, u32)> + 'a {
    let mut styled = styled.peekable();
    let mut over = over.into_iter().flatten().peekable();
    std::iter::from_fn(move || match (styled.peek(), over.peek()) {
        (Some((pos, _)), Some((other, _))) if pos < *other => styled.next(),
        (held, Some((other, _))) => {
            if held.is_some_and(|(pos, _)| pos == *other) {
                styled.next();
            }
            over.next().map(|(pos, style)| (*pos, *style))
        }
        (_, None) => styled.next(),
    })
}

/// Appends what follows the cells of a sheet, up to the end of its part: the text of the package
/// the sheet was read from, or else what the model holds.
fn push_sheet_tail(
    out: &mut String,
    sheet: SheetView<'_>,
    translator: &Translator,
    framing: Framing<'_>,
    rules: Option<&mut conditional::Rules<'_>>,
) -> Result<(), Error> {
    if let Some((opaque, _)) = framing
        && !opaque.frame.tail.is_empty()
    {
        out.push_str(&String::from_utf8_lossy(&opaque.frame.tail));
        return Ok(());
    }
    if sheet.is_protected() {
        out.push_str(r#"<sheetProtection sheet="1" objects="1" scenarios="1"/>"#);
    }
    if let Some(filter) = sheet.autofilter() {
        out.push_str(&crate::autofilter::render(filter));
    }
    push_merged_areas(out, sheet.merged_areas());
    let convert = |body: &str| translator.validation_formula(body);
    if let Some(rules) = rules {
        rules.render(out, sheet.conditional_formats(), &convert)?;
    }
    out.push_str(&crate::validation::render(sheet.validations(), &convert)?);
    // A sheet of a package keeps its table parts in the package.
    if framing.is_none() {
        out.push_str(&tables::references(sheet));
    }
    out.push_str("</worksheet>");
    Ok(())
}

fn push_merged_areas(out: &mut String, areas: &[(CellPos, CellPos)]) {
    if areas.is_empty() {
        return;
    }
    let _ = write!(out, r#"<mergeCells count="{}">"#, areas.len());
    for &(first, last) in areas {
        let _ = write!(
            out,
            r#"<mergeCell ref="{}:{}"/>"#,
            address(first),
            address(last)
        );
    }
    out.push_str("</mergeCells>");
}

/// The attributes of the rows of a sheet as runs, handed out row by row.
struct RowAttributes<'a> {
    runs: Vec<(u32, u32, &'a LineAttrs)>,
    run: usize,
    next: Option<u32>,
}

impl<'a> RowAttributes<'a> {
    fn new(runs: Vec<(u32, u32, &'a LineAttrs)>) -> Self {
        let next = runs.first().map(|(first, _, _)| *first);
        Self { runs, run: 0, next }
    }

    /// The first row that has attributes and was not handed out.
    fn next_row(&self) -> Option<u32> {
        self.next
    }

    /// The attributes of `row`, which are handed out once.
    fn take(&mut self, row: u32) -> Option<&'a LineAttrs> {
        if self.next != Some(row) {
            return None;
        }
        let (_, last, attrs) = self.runs[self.run];
        if row < last {
            self.next = Some(row + 1);
        } else {
            self.run += 1;
            self.next = self.runs.get(self.run).map(|(first, _, _)| *first);
        }
        Some(attrs)
    }
}

/// Writes the attributes of a row after its address; those the model does not interpret are
/// written when `extra` is set.
fn write_row_attributes(out: &mut String, attrs: &LineAttrs, extra: bool) {
    if let Some(size) = attrs.size {
        let _ = write!(out, r#" ht="{}""#, size.in_points());
    }
    if attrs.custom {
        out.push_str(r#" customHeight="1""#);
    }
    if attrs.visibility.is_hidden() {
        out.push_str(r#" hidden="1""#);
    }
    if let Some(style) = attrs.style {
        let _ = write!(out, r#" s="{style}" customFormat="1""#);
    }
    if extra && !attrs.extra.is_empty() {
        out.push(' ');
        out.push_str(&attrs.extra);
    }
}

/// The part of the sheet before its cells.
/// The part of the sheet before its cells. A part that the writer builds for a workbook whose
/// styles it builds too has the `<sheetFormatPr>` of [`columns::sheet_format`].
fn sheet_head(sheet: SheetView<'_>, framing: Framing<'_>, digit: f64, built: bool) -> String {
    match framing {
        Some((opaque, _)) if !opaque.frame.head.is_empty() => columns::put(
            &with_dimension(&String::from_utf8_lossy(&opaque.frame.head), sheet),
            sheet,
            true,
            digit,
        ),
        _ => columns::put(
            &format!(
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="{MAIN_NAMESPACE}">{}"#,
                if built {
                    columns::sheet_format(sheet, digit)
                } else {
                    String::new()
                }
            ),
            sheet,
            framing.is_some(),
            digit,
        ),
    }
}

/// `head` with the `dimension` element it has, if any, set to the extent of the sheet.
fn with_dimension(head: &str, sheet: SheetView<'_>) -> String {
    let Some(start) = head.find("<dimension") else {
        return head.to_owned();
    };
    let Some(length) = head.get(start..).and_then(|rest| rest.find("/>")) else {
        return head.to_owned();
    };
    let reference = sheet.extent().map_or_else(
        || "A1".to_owned(),
        |(first, last)| {
            if first == last {
                address(first)
            } else {
                format!("{}:{}", address(first), address(last))
            }
        },
    );
    format!(
        r#"{}<dimension ref="{reference}"/>{}"#,
        head.get(..start).unwrap_or_default(),
        head.get(start + length + 2..).unwrap_or_default()
    )
}

/// Writes the cell at `pos`, which holds `cell` and has the style `style`; either may be absent.
fn write_cell(
    out: &mut String,
    context: &CellContext<'_>,
    strings: &mut StringTable,
    pos: CellPos,
    cell: Option<&CellView<'_>>,
    style: Option<u32>,
) -> Result<(), Error> {
    let style_attribute = style.map_or_else(String::new, |style| format!(r#" s="{style}""#));
    let Some(cell) = cell else {
        let _ = write!(out, r#"<c r="{}"{style_attribute}/>"#, address(pos));
        return Ok(());
    };
    let formula = if context.array_members.contains(&pos) {
        None
    } else {
        cell.formula
    };
    let kind = match (&cell.value, &formula) {
        (ValueRef::Number(_) | ValueRef::Empty, _) => "",
        (ValueRef::Bool(_), _) => r#" t="b""#,
        (ValueRef::Error(_), _) => r#" t="e""#,
        (ValueRef::Text(_), Some(_)) => r#" t="str""#,
        (ValueRef::Text(_), None) if context.inline => r#" t="inlineStr""#,
        (ValueRef::Text(_), None) => r#" t="s""#,
    };
    let _ = write!(out, r#"<c r="{}"{style_attribute}{kind}>"#, address(pos));
    if let Some(formula) = &formula {
        write_formula(out, context, pos, formula)?;
    }
    match &cell.value {
        ValueRef::Empty => {}
        ValueRef::Number(number) => {
            // Only the result of a formula keeps the sign of a zero.
            let number = if cell.formula.is_none() {
                *number + 0.0
            } else {
                *number
            };
            value(out, &number_text(number));
        }
        ValueRef::Bool(flag) => value(out, if *flag { "1" } else { "0" }),
        ValueRef::Error(kind) => value(out, error_text(kind)),
        ValueRef::Text(text) if formula.is_some() => {
            out.push_str("<v>");
            push_text(out, text);
            out.push_str("</v>");
        }
        ValueRef::Text(text) if context.inline => {
            out.push_str(r#"<is><t xml:space="preserve">"#);
            push_text(out, text);
            out.push_str("</t></is>");
        }
        ValueRef::Text(text) => {
            // The formatting of a text stays while the text is as it was.
            let number = match context.sheet.rich_text(pos) {
                Some((plain, formatted)) if plain == *text => {
                    strings.number_of_formatted(formatted)
                }
                _ => strings.number_of(text),
            };
            value(out, &number.to_string());
        }
    }
    out.push_str("</c>");
    Ok(())
}

fn value(out: &mut String, text: &str) {
    out.push_str("<v>");
    out.push_str(text);
    out.push_str("</v>");
}

/// The error as XLSX writes it. The codes only `LibreOffice` has are written as it writes them:
/// the add-in that is not found as `#NAME?`, the codes of a missing argument, of no convergence and
/// of an array that cannot be built as `#N/A`, and the others as `#VALUE!`.
fn error_text(kind: &ErrorKind) -> &str {
    match kind {
        ErrorKind::Other(code) => match &**code {
            "#ADDIN?" => "#NAME?",
            "Err:517" | "Err:518" | "Err:523" | "Err:533" | "Err:536" | "Err:539" => "#N/A",
            _ => "#VALUE!",
        },
        known => known.as_text(),
    }
}

fn write_formula(
    out: &mut String,
    context: &CellContext<'_>,
    pos: CellPos,
    formula: &FormulaRef<'_>,
) -> Result<(), Error> {
    let sheet = context.sheet;
    let text = match formula {
        FormulaRef::Shared { index } => {
            if let Some(base) = context.shared.get(index) {
                out.push_str("<f>");
                push_text(out, &context.translator.member(base, pos)?);
                out.push_str("</f>");
            }
            return Ok(());
        }
        FormulaRef::Text(text) => text,
    };
    let array = sheet
        .array_areas()
        .iter()
        .find(|(first, _)| *first == pos)
        .copied();
    if let Some((first, last)) = array {
        let _ = write!(
            out,
            r#"<f t="array" ref="{}:{}">"#,
            address(first),
            address(last)
        );
    } else {
        out.push_str("<f>");
    }
    push_text(out, &context.translator.text(text)?);
    out.push_str("</f>");
    Ok(())
}

#[cfg(test)]
mod tests {
    use std::io::Cursor;

    use sheetrs_core::{Cell, CellPos, Formula, Value};

    use super::*;

    fn constant(value: Value) -> Cell {
        Cell {
            value,
            formula: None,
            stale: false,
        }
    }

    fn pos(row: u32, col: u32) -> CellPos {
        CellPos { row, col }
    }

    fn written_and_read_back() -> Result<Workbook, Box<dyn std::error::Error>> {
        let mut workbook = Workbook::new();
        let mut sheet = workbook.sheet_builder("Datos & más");
        sheet.set(pos(0, 0), &constant(Value::Number(0.1 + 0.2)))?;
        sheet.set(pos(0, 1), &constant(Value::Text("a_x0041_\u{1}b".into())))?;
        sheet.set(pos(1, 0), &constant(Value::Bool(true)))?;
        sheet.set(pos(1, 1), &constant(Value::Error(ErrorKind::Na)))?;
        sheet.set(
            pos(2, 0),
            &Cell {
                value: Value::Number(3.0),
                formula: Some(Formula::Text("SUM(A1:A2)".to_owned())),
                stale: false,
            },
        )?;
        sheet.finish();
        let mut package = Cursor::new(Vec::new());
        write(&workbook, &mut package)?;
        package.set_position(0);
        Ok(crate::read(package)?)
    }

    #[test]
    fn a_written_sheet_reads_back_with_its_name() -> Result<(), Box<dyn std::error::Error>> {
        let read = written_and_read_back()?;
        let sheet = read.sheets().next().ok_or("no sheet")?;
        assert_eq!(sheet.name(), "Datos & más");
        Ok(())
    }

    #[test]
    fn a_negative_zero_is_saved_with_its_sign_only_for_a_formula()
    -> Result<(), Box<dyn std::error::Error>> {
        let mut workbook = Workbook::new();
        let mut sheet = workbook.sheet_builder("S");
        sheet.set(pos(0, 0), &constant(Value::Number(-0.0)))?;
        sheet.set(
            pos(0, 1),
            &Cell {
                value: Value::Number(-0.0),
                formula: Some(Formula::Text("-1*0".to_owned())),
                stale: false,
            },
        )?;
        sheet.finish();
        let mut package = Cursor::new(Vec::new());
        write(&workbook, &mut package)?;
        package.set_position(0);
        let read = crate::read(package)?;
        let sheet = read.sheets().next().ok_or("no sheet")?;
        let negative = |col| {
            sheet.get(pos(0, col)).map(
                |cell| matches!(cell.value, ValueRef::Number(number) if number.is_sign_negative()),
            )
        };
        assert_eq!((negative(0), negative(1)), (Some(false), Some(true)));
        Ok(())
    }

    #[test]
    fn a_written_number_reads_back_with_fifteen_digits() -> Result<(), Box<dyn std::error::Error>> {
        let read = written_and_read_back()?;
        let sheet = read.sheets().next().ok_or("no sheet")?;
        assert_eq!(
            sheet.get(pos(0, 0)).ok_or("A1")?.value,
            ValueRef::Number(0.3)
        );
        Ok(())
    }

    #[test]
    fn a_written_text_reads_back_with_its_escapes() -> Result<(), Box<dyn std::error::Error>> {
        let read = written_and_read_back()?;
        let sheet = read.sheets().next().ok_or("no sheet")?;
        assert_eq!(
            sheet.get(pos(0, 1)).ok_or("B1")?.value,
            ValueRef::Text("a_x0041_\u{1}b")
        );
        Ok(())
    }

    #[test]
    fn a_written_boolean_reads_back() -> Result<(), Box<dyn std::error::Error>> {
        let read = written_and_read_back()?;
        let sheet = read.sheets().next().ok_or("no sheet")?;
        assert_eq!(
            sheet.get(pos(1, 0)).ok_or("A2")?.value,
            ValueRef::Bool(true)
        );
        Ok(())
    }

    #[test]
    fn a_written_error_reads_back() -> Result<(), Box<dyn std::error::Error>> {
        let read = written_and_read_back()?;
        let sheet = read.sheets().next().ok_or("no sheet")?;
        assert_eq!(
            sheet.get(pos(1, 1)).ok_or("B2")?.value,
            ValueRef::Error(ErrorKind::Na)
        );
        Ok(())
    }

    #[test]
    fn a_written_formula_reads_back_with_its_text() -> Result<(), Box<dyn std::error::Error>> {
        let read = written_and_read_back()?;
        let sheet = read.sheets().next().ok_or("no sheet")?;
        let formula = sheet.get(pos(2, 0)).ok_or("A3")?;
        assert_eq!(formula.formula, Some(FormulaRef::Text("SUM(A1:A2)")));
        Ok(())
    }
}
