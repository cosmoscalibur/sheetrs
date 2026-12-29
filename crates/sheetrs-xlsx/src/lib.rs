//! Streaming reader of XLSX workbooks into the sheetrs model.
//!
//! The workbook part is `xl/workbook.xml`, its relationships are in
//! `xl/_rels/workbook.xml.rels` and the shared strings in `xl/sharedStrings.xml`;
//! worksheets are read one at a time without loading the whole part into memory.
//!
//! Cell contents are read as `LibreOffice` loads them, including text that does not
//! fit the cell type. A formula whose cached result is missing is read with an empty value.

mod autofilter;
mod calc;
mod capture;
mod codepage;
mod colors;
mod columns;
mod error;
mod lexical;
mod names;
mod namespaces;
mod parallel;
mod parts;
mod refquirk;
mod sheet_rules;
mod styles;
mod tables;
mod validation;
mod vba;
mod worksheet;
mod write;
mod xml;

use std::io::{BufReader, Read, Seek};

use sheetrs_core::{
    DateSystem, FormulaRef, Frame, OpaquePackage, OpaquePart, PackageFormat, SheetBuilder,
    SheetOpaque, Workbook,
};
use zip::ZipArchive;
use zip::result::ZipError;

pub use error::Error;
pub use write::write;

use parts::{
    RELATIONSHIPS_PART, WORKBOOK_PART, parse_external_link, parse_relationships,
    parse_shared_strings, parse_workbook,
};
use worksheet::{ReadMode, ValueContext, parse_worksheet};

/// The most bytes of package entries that a workbook carries to write them back.
const MAX_OPAQUE_BYTES: u64 = 1 << 29;
const CALC_CHAIN_PART: &str = "xl/calcChain.xml";
const APP_PROPERTIES_PART: &str = "docProps/app.xml";
const ROOT_RELATIONSHIPS_PART: &str = "_rels/.rels";
const CONTENT_TYPES_PART: &str = "[Content_Types].xml";
const BUFFER_BYTES: usize = 64 * 1024;
/// The most bytes of a VBA project that the reader looks at.
const MAX_VBA_PROJECT_BYTES: u64 = 1 << 26;
/// Worksheets smaller than this are read on one thread even when more are allowed.
const PARALLEL_MIN_BYTES: u64 = 2 * 1024 * 1024;

/// Reads a workbook from an XLSX package.
///
/// # Errors
///
/// [`Error::Zip`] when the input is not a ZIP package, [`Error::MissingPart`]
/// when a part the workbook refers to is absent, and [`Error::Xml`] or
/// [`Error::Malformed`] when a part cannot be read.
pub fn read<R: Read + Seek>(source: R) -> Result<Workbook, Error> {
    read_with_workers(source, 1)
}

/// How many worksheets `read_parallel` has read in blocks so far in this process, which is what the
/// tests of the reader look at to tell that a worksheet was read that way and not in one piece.
#[doc(hidden)]
#[must_use]
pub fn worksheets_read_in_blocks() -> usize {
    parallel::READ_IN_BLOCKS.load(std::sync::atomic::Ordering::Relaxed)
}

/// Reads a workbook like [`read`], parsing the large worksheets in blocks of rows on up to
/// `workers` threads. One worker, or a target without threads, reads like [`read`]; the number to
/// give is what `std::thread::available_parallelism` says, which is an error, and so one worker,
/// where the target has no threads.
///
/// A worksheet is read in blocks only while its blocks are plain: whatever makes the reading
/// depend on what came before a block, it is read in one piece instead, so that the workbook and
/// the errors are those of [`read`]. That is the case for a worksheet whose blocks hold a cell at
/// the same address, a row without its `r` attribute, a row inside a row, a declaration of a
/// namespace or a prefixed row, a `sheetData` that ends before the last block, or anything that
/// is not well-formed XML.
///
/// # Errors
///
/// The same as [`read`].
pub fn read_parallel<R: Read + Seek>(source: R, workers: usize) -> Result<Workbook, Error> {
    // A WASM target has no threads to start: `thread::scope` panics there instead of failing.
    let workers = if cfg!(target_family = "wasm") {
        1
    } else {
        workers
    };
    read_with_workers(source, workers)
}

fn read_with_workers<R: Read + Seek>(mut source: R, workers: usize) -> Result<Workbook, Error> {
    let size = source.seek(std::io::SeekFrom::End(0)).ok();
    let mut archive = ZipArchive::new(source)?;

    let mut workbook_part = parse_workbook(
        open_part(&mut archive, WORKBOOK_PART, false)?
            .ok_or_else(|| Error::MissingPart(WORKBOOK_PART.to_owned()))?,
    )?;
    if workbook_part.frame.prefixed {
        // A prefix declared below the root: the part is read again with its prefixes removed.
        workbook_part = parse_workbook(
            open_part(&mut archive, WORKBOOK_PART, true)?
                .ok_or_else(|| Error::MissingPart(WORKBOOK_PART.to_owned()))?,
        )?;
    }
    let targets = parse_relationships(open(&mut archive, RELATIONSHIPS_PART)?, RELATIONSHIPS_PART)?;
    let (shared_strings, shared_path) = read_shared_strings(&mut archive, &targets)?;

    let known_generator = generator_is_known(&mut archive);
    let context = ValueContext {
        known_generator,
        evidence_cache_seen: std::sync::atomic::AtomicBool::new(false),
        zero_cache_seen: std::sync::atomic::AtomicBool::new(false),
        array_readers_recalculated: std::sync::atomic::AtomicBool::new(false),
        shared_strings: &shared_strings.plain,
        formatted_strings: &shared_strings.formatted,
        date_system: workbook_part.date_system,
    };
    let mut workbook = Workbook::new();
    workbook.set_date_system(workbook_part.date_system);
    workbook.set_settings(workbook_part.settings.clone());
    let (styled, rule_styles) = read_default_font(&mut archive, &targets, &mut workbook)?;
    let width_digit = if styled {
        (workbook.digit_twips(), false)
    } else {
        (columns::DIGIT_WITHOUT_STYLES, true)
    };
    let mut sheet_parts = std::collections::HashSet::new();
    let mut prefixed = workbook_part.frame.prefixed;
    let active = workbook_part.active;
    for (position, entry) in workbook_part.sheets.into_iter().enumerate() {
        let name = unused_sheet_name(&workbook, &entry.name);
        // A sheet whose relationship is missing is an empty sheet.
        let Some(target) = targets
            .get(&entry.relationship_id)
            .map(|found| &found.target)
        else {
            add_empty_sheet(&mut workbook, name, entry.visibility);
            continue;
        };
        let part = resolve_target(target);
        // A sheet whose part is missing is an empty sheet too.
        if matches!(archive.by_name(&part), Err(ZipError::FileNotFound)) {
            add_empty_sheet(&mut workbook, name, entry.visibility);
            continue;
        }
        prefixed |= read_sheet(
            &mut archive,
            &mut workbook,
            &context,
            (workers, (width_digit, &rule_styles)),
            (name, entry),
            &part,
        )?;
        read_tables(&mut archive, &mut workbook, position, &part)?;
        sheet_parts.insert(part);
    }
    open_on_sheet(&mut workbook, active)?;
    refquirk::settle(&mut workbook)?;
    mark_stale_on_load(&context, &mut workbook);
    let named = read_external_links(
        &mut archive,
        &targets,
        &workbook_part.external_references,
        &mut workbook,
    )?;
    names::load_names(&mut workbook, &workbook_part.defined_names, &named)?;
    name_unlisted_documents(&mut workbook, &named);
    list_vba_project(&mut archive, &targets, &mut workbook)?;
    let created = read_created(&mut archive)?;
    workbook.set_file_properties(sheetrs_core::FileProperties {
        created,
        size,
        extension: None,
    });
    // Entries too large to keep are not carried: the workbook says so, and the writer of XLSX
    // refuses to write what it would lose without saying.
    let carried = if prefixed {
        Err("a part of the package names its elements with a prefix")
    } else {
        unread_parts(&mut archive, &sheet_parts, shared_path.as_deref())?.ok_or(
            "the entries of the package that are not interpreted add up to more than 512 MiB",
        )
    };
    match carried {
        // A workbook part that holds nothing that is read leaves nothing to carry.
        _ if workbook_part.root_foreign => {}
        Ok(parts) => workbook.set_opaque(OpaquePackage {
            parts,
            ..opaque_package(
                workbook_part.frame,
                workbook_part.date_system,
                shared_path,
                sheet_parts,
            )
        }),
        Err(reason) => workbook.set_uncarried(reason),
    }
    Ok(workbook)
}

/// Makes the sheet at `active` the one the workbook opens on, after giving a workbook with no
/// sheet the one that `LibreOffice` makes.
fn open_on_sheet(workbook: &mut Workbook, active: usize) -> Result<(), Error> {
    if workbook.sheets().len() == 0 {
        add_empty_sheet(
            workbook,
            "Sheet1".to_owned(),
            sheetrs_core::Visibility::Visible,
        );
    }
    workbook
        .set_active_sheet(active)
        .map_err(|_| Error::malformed(WORKBOOK_PART, "an active sheet that is not read"))
}

/// Reads the sheet `name` of the workbook from `part`, and says whether the part names its
/// elements with a prefix that the model cannot carry.
fn read_sheet<R: Read + Seek>(
    archive: &mut ZipArchive<R>,
    workbook: &mut Workbook,
    context: &ValueContext<'_>,
    (workers, (width_digit, rule_styles)): (usize, ((f64, bool), &sheet_rules::Styles)),
    (name, entry): (String, parts::SheetEntry),
    part: &str,
) -> Result<bool, Error> {
    let part = part.to_owned();
    let name_again = name.clone();
    let mut sheet = workbook.sheet_builder(name.clone());
    sheet.set_visibility(entry.visibility);
    let frame = {
        let source =
            open_part(archive, &part, false)?.ok_or_else(|| Error::MissingPart(part.clone()))?;
        match source {
            namespaces::Source::Entry(file)
                if workers > 1 && file.get_ref().size() >= PARALLEL_MIN_BYTES =>
            {
                parallel::parse_worksheet(file, &mut sheet, context, &part, workers)?
            }
            source => Some(parse_worksheet(
                source,
                &mut sheet,
                context,
                &part,
                ReadMode::Whole,
            )?),
        }
    };
    let frame = if let Some(frame) = frame {
        frame
    } else {
        // The blocks overlapped: only reading the part in order resolves the addresses.
        sheet.discard();
        sheet = workbook.sheet_builder(name);
        sheet.set_visibility(entry.visibility);
        let file =
            open_part(archive, &part, false)?.ok_or_else(|| Error::MissingPart(part.clone()))?;
        parse_worksheet(file, &mut sheet, context, &part, ReadMode::Whole)?
    };
    // A prefix that is declared below the root is not found by the first look at the part:
    // the part is read again with its prefixes removed.
    let frame = if frame.prefixed {
        sheet.discard();
        sheet = workbook.sheet_builder(name_again);
        sheet.set_visibility(entry.visibility);
        let source =
            open_part(archive, &part, true)?.ok_or_else(|| Error::MissingPart(part.clone()))?;
        parse_worksheet(source, &mut sheet, context, &part, ReadMode::Whole)?
    } else {
        frame
    };
    let prefixed = carry(
        &mut sheet,
        frame,
        (&part, width_digit, rule_styles),
        entry.attributes,
    )?;
    sheet.finish_loaded();
    Ok(prefixed)
}

/// The shared strings of the package and the part that holds them. The part is the one that the
/// relationship of type `sharedStrings` with the smallest id names, whatever its place in the part
/// of the relationships; `LibreOffice` reads no other, and a relationship whose part is missing
/// gives no strings.
fn read_shared_strings<R: Read + Seek>(
    archive: &mut ZipArchive<R>,
    targets: &std::collections::HashMap<String, parts::Relationship>,
) -> Result<(parts::SharedStrings, Option<String>), Error> {
    let path = targets
        .iter()
        .filter(|(_, found)| {
            !found.external && found.kind.to_ascii_lowercase().ends_with("/sharedstrings")
        })
        .min_by_key(|(id, _)| id.as_str())
        .map(|(_, found)| resolve_target(&found.target));
    let strings = match &path {
        Some(path) => open_part(archive, path, false)?
            .map(|source| parse_shared_strings(source, path))
            .transpose()?,
        None => None,
    };
    let path = path.filter(|_| strings.is_some());
    Ok((
        strings.unwrap_or_else(|| parts::SharedStrings {
            plain: Vec::new(),
            formatted: std::collections::HashMap::new(),
        }),
        path,
    ))
}

/// Adds to `workbook` a sheet with no cells, called `name`.
fn add_empty_sheet(workbook: &mut Workbook, name: String, visibility: sheetrs_core::Visibility) {
    let mut sheet = workbook.sheet_builder(name);
    sheet.set_visibility(visibility);
    sheet.finish_loaded();
}

/// The name that the next sheet of `workbook` gets when the package names it `name`.
fn unused_sheet_name(workbook: &Workbook, name: &str) -> String {
    let existing: Vec<&str> = workbook.sheets().map(|sheet| sheet.name()).collect();
    sheetrs_io::sheet_name(&existing, name, sheetrs_io::SheetNaming::Xlsx)
}

/// The package a workbook was read from, without the entries that it carries.
fn opaque_package(
    frame: Frame,
    date_system: DateSystem,
    shared_strings: Option<String>,
    sheet_parts: std::collections::HashSet<String>,
) -> OpaquePackage {
    OpaquePackage {
        format: PackageFormat::Xlsx,
        parts: Vec::new(),
        frame,
        date_system,
        pristine: None,
        shared_strings,
        sheet_parts: sheet_parts.into_iter().collect(),
    }
}

/// Marks what only the whole workbook tells is calculated again: every formula when the plain
/// ones cache zeros and nothing else that is trusted, and the array formulas, with their readers,
/// when a cell asks for it.
fn mark_stale_on_load(context: &ValueContext<'_>, workbook: &mut Workbook) {
    let order = std::sync::atomic::Ordering::Relaxed;
    if context.zero_cache_seen.load(order) && !context.evidence_cache_seen.load(order) {
        workbook.mark_formulas_stale();
    }
    if context.array_readers_recalculated.load(order) {
        workbook.mark_array_formulas_stale();
    }
}

/// Lists in `workbook` the documents that the external links of the package name, and says for
/// each link, in order, whether it names one.
fn read_external_links<R: Read + Seek>(
    archive: &mut ZipArchive<R>,
    targets: &std::collections::HashMap<String, parts::Relationship>,
    references: &[String],
    workbook: &mut Workbook,
) -> Result<Vec<bool>, Error> {
    let mut named = Vec::with_capacity(references.len());
    for (position, reference) in references.iter().enumerate() {
        // A link that cannot be read names no document, and the workbook loads without it.
        let target = match external_target(archive, targets, reference) {
            Err(Error::Xml { .. } | Error::Malformed { .. }) => None,
            other => other?,
        };
        named.push(target.is_some());
        if let Some(target) = target {
            // The formulas name the link by its place in `externalReferences`, from 1.
            workbook.add_numbered_external_link(
                position + 1,
                &sheetrs_io::external_document_name(&target),
            );
            // The formulas read the link by its cache, which is empty when the part holds none.
            let cache = external_cache(archive, targets, reference)?.unwrap_or_default();
            workbook.set_external_cache(position + 1, cache);
        }
    }
    Ok(named)
}

/// Lists the documents that the formulas of the cells refer to by a number that no link of the
/// package names: `LibreOffice` names such a document by the number.
fn name_unlisted_documents(workbook: &mut Workbook, named: &[bool]) {
    let mut unlisted = std::collections::BTreeSet::new();
    for sheet in workbook.sheets() {
        for (_, cell) in sheet.cells() {
            let Some(FormulaRef::Text(text)) = cell.formula else {
                continue;
            };
            if !text.contains('[') {
                continue;
            }
            for index in sheetrs_core::external_numbers(text) {
                if index == 0 || !named.get(index - 1).copied().unwrap_or(false) {
                    unlisted.insert(index);
                }
            }
        }
    }
    for index in unlisted {
        workbook.add_external_link(&index.to_string());
    }
}

/// Gives `workbook` the default font that the styles part of the package names, if it names one;
/// returns whether the package has a styles part, and what that part gives to the rules.
fn read_default_font<R: Read + Seek>(
    archive: &mut ZipArchive<R>,
    targets: &std::collections::HashMap<String, parts::Relationship>,
    workbook: &mut Workbook,
) -> Result<(bool, sheet_rules::Styles), Error> {
    // With two relationships of styles the one with the smaller id is read.
    let styles = targets
        .iter()
        .filter(|(_, found)| found.kind.ends_with("/styles"))
        .min_by_key(|(id, _)| id.as_str())
        .map(|(_, found)| resolve_target(&found.target));
    let Some(styles) = styles else {
        return Ok((false, sheet_rules::Styles::default()));
    };
    // The theme is the one of the relationship of type `theme` with the smaller id.
    let theme_part = targets
        .iter()
        .filter(|(_, found)| !found.external && found.kind.ends_with("/theme"))
        .min_by_key(|(id, _)| id.as_str())
        .map(|(_, found)| resolve_target(&found.target));
    let theme = match theme_part {
        Some(part) => open_optional(archive, &part)?.and_then(colors::parse_theme),
        None => None,
    };
    if let Some(part) = open_optional(archive, &styles)?
        && let Ok(styles) = parts::parse_cell_styles(part, theme.clone())
    {
        workbook.set_cell_styles(styles.cells);
        if let Some(normal) = styles.normal {
            workbook.set_default_cell_style(normal);
        }
    }
    let mut rules = sheet_rules::Styles::default();
    if let Some(part) = open_optional(archive, &styles)? {
        (rules.palette, rules.differential) = parts::parse_differential_styles(part, theme);
    }
    let Some(part) = open_optional(archive, &styles)? else {
        return Ok((false, rules));
    };
    match parts::parse_default_font(part) {
        Ok(Some((font, size))) => workbook.set_default_font(&font, size),
        Ok(None) => {}
        Err(reason) => workbook.set_default_font_issue(&format!("{styles}: {reason}")),
    }
    // Without a style `Normal` the default cell style of `LibreOffice` keeps its own font.
    if !open_optional(archive, &styles)?.is_some_and(parts::names_normal_style) {
        workbook.set_cell_style_digit_twips(
            sheetrs_core::digit_twips("Liberation Sans", 10.0)
                .expect("Liberation Sans 10 is measured"),
        );
    }
    Ok((true, rules))
}

/// Gives `sheet` what it carries from the part at `part`, whose columns the model reads, with the
/// default width of its columns converted with a digit of `digit` twips, and the widths of its
/// elements `<col>` too when `own` says so (a package without a styles part); returns whether the
/// part names its elements with a prefix.
fn carry(
    sheet: &mut SheetBuilder<'_>,
    mut frame: Frame,
    (part, (digit, own), rules): (&str, (f64, bool), &sheet_rules::Styles),
    entry: String,
) -> Result<bool, Error> {
    let prefixed = frame.prefixed;
    columns::take(&mut frame.head, sheet, part, own.then_some(digit))?;
    sheet.set_default_column_width(Some(columns::read_default_width(&frame.head, digit, part)?));
    autofilter::mark(&frame.tail, sheet, part)?;
    autofilter::read(&frame.tail, sheet, part)?;
    validation::read(&frame.tail, sheet, part)?;
    sheet_rules::read(&frame.tail, sheet, part, rules)?;
    sheet.set_opaque(SheetOpaque {
        frame,
        part: part.to_owned(),
        entry,
    });
    Ok(prefixed)
}

/// The entries of the package that the model replaces when it writes: the workbook part, the
/// sheets and the shared strings. Every other entry is returned as it is, except the calculation
/// chain, which `LibreOffice` does not write and which is dropped with what names it; `None` when
/// the entries hold more than [`MAX_OPAQUE_BYTES`].
fn unread_parts<R: Read + Seek>(
    archive: &mut ZipArchive<R>,
    sheet_parts: &std::collections::HashSet<String>,
    shared_strings: Option<&str>,
) -> Result<Option<Vec<OpaquePart>>, Error> {
    let mut parts = Vec::new();
    let mut total: u64 = 0;
    for index in 0..archive.len() {
        let file = archive.by_index(index)?;
        let name = file.name()?.into_owned();
        if file.is_dir()
            || name == WORKBOOK_PART
            || shared_strings == Some(name.as_str())
            || sheet_parts.contains(&name)
        {
            continue;
        }
        let mut bytes = Vec::new();
        file.take(MAX_OPAQUE_BYTES - total + 1)
            .read_to_end(&mut bytes)
            .map_err(|error| Error::Zip(ZipError::Io(error)))?;
        total += u64::try_from(bytes.len()).unwrap_or(u64::MAX);
        if total > MAX_OPAQUE_BYTES {
            return Ok(None);
        }
        parts.push(OpaquePart { name, bytes });
    }
    let references = [CONTENT_TYPES_PART, RELATIONSHIPS_PART];
    let editable = references.iter().all(|name| {
        parts
            .iter()
            .find(|part| part.name == *name)
            .is_none_or(|part| std::str::from_utf8(&part.bytes).is_ok())
    });
    if editable {
        parts.retain(|part| part.name != CALC_CHAIN_PART);
        for part in &mut parts {
            if references.contains(&part.name.as_str()) {
                part.bytes = without_calc_chain(&part.bytes);
            }
        }
    }
    Ok(Some(parts))
}

/// `part` without the elements that name the calculation chain: its relationship and its content
/// type.
fn without_calc_chain(part: &[u8]) -> Vec<u8> {
    let text = String::from_utf8_lossy(part);
    let mut kept = String::with_capacity(text.len());
    let mut rest = text.as_ref();
    while let Some(start) = rest.find('<') {
        let (before, from) = rest.split_at(start);
        kept.push_str(before);
        let Some(end) = from.find('>').map(|close| close + 1) else {
            break;
        };
        let element = &from[..end];
        let starts = |name: &str| {
            element
                .strip_prefix(name)
                .is_some_and(|rest| rest.starts_with(char::is_whitespace))
        };
        let names_the_chain = (starts("<Override") && element.contains("/xl/calcChain.xml"))
            || (starts("<Relationship")
                && (element.contains("/calcChain\"") || element.contains("/calcChain'")));
        if !names_the_chain {
            kept.push_str(element);
        }
        rest = &from[end..];
    }
    kept.push_str(rest);
    kept.into_bytes()
}

/// Adds to `workbook` the modules of its VBA project, if it has one.
fn list_vba_project<R: Read + Seek>(
    archive: &mut ZipArchive<R>,
    targets: &std::collections::HashMap<String, parts::Relationship>,
    workbook: &mut Workbook,
) -> Result<(), Error> {
    // Of several projects, the one with the first relationship id is read.
    let Some(relationship) = targets
        .iter()
        .filter(|(_, found)| found.kind.ends_with("/vbaProject"))
        .min_by_key(|(id, _)| id.as_str())
        .map(|(_, found)| found)
    else {
        return Ok(());
    };
    let part = resolve_target(&relationship.target);
    let Some(file) = open_optional(archive, &part)? else {
        return Ok(());
    };
    let mut bytes = Vec::new();
    file.take(MAX_VBA_PROJECT_BYTES + 1)
        .read_to_end(&mut bytes)
        .map_err(|error| Error::Zip(ZipError::Io(error)))?;
    // A project of that size is not read, as it is not one that people write.
    if u64::try_from(bytes.len()).is_ok_and(|length| length > MAX_VBA_PROJECT_BYTES) {
        return Ok(());
    }
    if let Some((library, modules)) = vba::project(&bytes) {
        for (name, code) in modules {
            let module = sheetrs_core::MacroModule {
                kind: sheetrs_core::MacroKind::Vba,
                library: library.clone(),
                name,
            };
            workbook.add_macro_module_with_code(module, code);
        }
    }
    Ok(())
}

/// Adds the tables that the relationships of the sheet `part` name to the sheet at `position`.
fn read_tables<R: Read + Seek>(
    archive: &mut ZipArchive<R>,
    workbook: &mut Workbook,
    position: usize,
    part: &str,
) -> Result<(), Error> {
    let (directory, name) = part.rsplit_once('/').unwrap_or(("", part));
    let relationships = format!("{directory}/_rels/{name}.rels");
    let Some(file) = open_optional(archive, &relationships)? else {
        return Ok(());
    };
    let mut targets: Vec<(String, String)> = parse_relationships(file, &relationships)?
        .into_iter()
        .filter(|(_, found)| !found.external && found.kind.ends_with("/table"))
        .map(|(id, found)| (id, part_beside(directory, &found.target)))
        .collect();
    targets.sort_unstable();
    for (_, table) in targets {
        let Some(file) = open_optional(archive, &table)? else {
            continue;
        };
        if let Some(found) = tables::parse_table(file, &table)? {
            workbook.add_table(position, found);
        }
    }
    Ok(())
}

/// The part that `target`, written in the relationships of a part of `directory`, names.
fn part_beside(directory: &str, target: &str) -> String {
    if let Some(absolute) = target.strip_prefix('/') {
        return absolute.to_owned();
    }
    let mut segments: Vec<&str> = directory
        .split('/')
        .filter(|part| !part.is_empty())
        .collect();
    for segment in target.split('/') {
        match segment {
            "." | "" => {}
            ".." => {
                segments.pop();
            }
            other => segments.push(other),
        }
    }
    segments.join("/")
}

/// What the external link part that the workbook relationship `reference` names keeps of its
/// document; a part that cannot be read keeps nothing.
fn external_cache<R: Read + Seek>(
    archive: &mut ZipArchive<R>,
    targets: &std::collections::HashMap<String, parts::Relationship>,
    reference: &str,
) -> Result<Option<sheetrs_core::ExternalCache>, Error> {
    let Some(target) = targets.get(reference) else {
        return Ok(None);
    };
    let part = resolve_target(&target.target);
    let Some(file) = open_optional(archive, &part)? else {
        return Ok(None);
    };
    Ok(parts::parse_external_cache(file, &part).ok())
}

/// Where the external link that the workbook relationship `reference` names points, as its part
/// says.
fn external_target<R: Read + Seek>(
    archive: &mut ZipArchive<R>,
    targets: &std::collections::HashMap<String, parts::Relationship>,
    reference: &str,
) -> Result<Option<String>, Error> {
    let Some(target) = targets.get(reference) else {
        return Ok(None);
    };
    let part = resolve_target(&target.target);
    let Some(file) = open_optional(archive, &part)? else {
        return Ok(None);
    };
    let Some(book) = parse_external_link(file, &part)? else {
        return Ok(None);
    };
    let (directory, name) = part.rsplit_once('/').unwrap_or(("", &part));
    let relationships = format!("{directory}/_rels/{name}.rels");
    let Some(file) = open_optional(archive, &relationships)? else {
        return Ok(None);
    };
    // Only a relationship of type `externalLinkPath` names the document, and an empty target
    // names none.
    Ok(parse_relationships(file, &relationships)?
        .remove(&book)
        .filter(|found| found.kind.ends_with("/externalLinkPath") && !found.target.is_empty())
        .map(|found| found.target))
}

fn open<'a, R: Read + Seek>(
    archive: &'a mut ZipArchive<R>,
    name: &str,
) -> Result<BufReader<zip::read::ZipFile<'a, R>>, Error> {
    open_optional(archive, name)?.ok_or_else(|| Error::MissingPart(name.to_owned()))
}

/// Opens the part `name` of the package, rewritten without prefixes when it names its elements
/// with one, so that what the readers and the writer know by name is what the part has.
fn open_part<'a, R: Read + Seek>(
    archive: &'a mut ZipArchive<R>,
    name: &str,
    force: bool,
) -> Result<Option<namespaces::Source<'a, R>>, Error> {
    let mut start = Vec::new();
    match archive.by_name(name) {
        Ok(file) => {
            file.take(namespaces::ROOT_BYTES as u64)
                .read_to_end(&mut start)
                .map_err(|error| Error::Zip(ZipError::Io(error)))?;
        }
        Err(ZipError::FileNotFound) => return Ok(None),
        Err(error) => return Err(error.into()),
    }
    if !force && !namespaces::names_with_prefix(&start) {
        return Ok(open_optional(archive, name)?.map(namespaces::Source::Entry));
    }
    let Some(mut part) = open_optional(archive, name)? else {
        return Ok(None);
    };
    let mut bytes = Vec::new();
    part.read_to_end(&mut bytes)
        .map_err(|error| Error::Zip(ZipError::Io(error)))?;
    Ok(Some(namespaces::Source::Rewritten(std::io::Cursor::new(
        namespaces::unprefixed(&bytes, name)?,
    ))))
}

/// Whether the package says it was saved by Excel or by `LibreOffice`, whose cached texts
/// `LibreOffice` keeps when it loads the formulas that hold them. A part that cannot be read says
/// nothing.
fn generator_is_known<R: Read + Seek>(archive: &mut ZipArchive<R>) -> bool {
    const APP_PROPERTIES_LIMIT: u64 = 64 * 1024;
    let Ok(Some(part)) = open_optional(archive, APP_PROPERTIES_PART) else {
        return false;
    };
    let mut text = String::new();
    if part
        .take(APP_PROPERTIES_LIMIT)
        .read_to_string(&mut text)
        .is_err()
    {
        return false;
    }
    text.split_once("<Application>")
        .and_then(|(_, rest)| rest.split_once("</Application>"))
        .is_some_and(|(name, _)| {
            name.starts_with("Microsoft Excel") || name.starts_with("LibreOffice")
        })
}

/// The creation date of the core properties: the part that the only relationship of the package
/// of that kind names, as `LibreOffice` finds it.
fn read_created<R: Read + Seek>(archive: &mut ZipArchive<R>) -> Result<Option<f64>, Error> {
    let Some(rels) = open_optional(archive, ROOT_RELATIONSHIPS_PART)? else {
        return Ok(None);
    };
    let mut named = parse_relationships(rels, ROOT_RELATIONSHIPS_PART)?
        .into_values()
        .filter(|found| found.kind.ends_with("/metadata/core-properties"));
    let (Some(core), None) = (named.next(), named.next()) else {
        return Ok(None);
    };
    let part = core.target.trim_start_matches('/');
    Ok(open_optional(archive, part)?.and_then(|source| parts::parse_created(source, part)))
}

fn open_optional<'a, R: Read + Seek>(
    archive: &'a mut ZipArchive<R>,
    name: &str,
) -> Result<Option<BufReader<zip::read::ZipFile<'a, R>>>, Error> {
    match archive.by_name(name) {
        Ok(file) => Ok(Some(BufReader::with_capacity(BUFFER_BYTES, file))),
        Err(ZipError::FileNotFound) => Ok(None),
        Err(error) => Err(error.into()),
    }
}

/// The package path of a relationship target, which is relative to `xl/` unless it starts with `/`.
fn resolve_target(target: &str) -> String {
    if let Some(absolute) = target.strip_prefix('/') {
        return absolute.to_owned();
    }
    let mut segments = vec!["xl"];
    for segment in target.split('/') {
        match segment {
            "." | "" => {}
            ".." => {
                segments.pop();
            }
            other => segments.push(other),
        }
    }
    segments.join("/")
}

#[cfg(test)]
mod tests {
    use super::{resolve_target, without_calc_chain};

    #[test]
    fn a_dropped_calculation_chain_is_not_named_in_the_content_types() {
        let types = br#"<Types><Override PartName="/xl/calcChain.xml" ContentType="x"/><Override PartName="/xl/styles.xml" ContentType="y"/></Types>"#;
        assert_eq!(
            String::from_utf8_lossy(&without_calc_chain(types)),
            r#"<Types><Override PartName="/xl/styles.xml" ContentType="y"/></Types>"#
        );
    }

    #[test]
    fn a_dropped_calculation_chain_is_not_named_in_the_relationships() {
        let rels = br#"<Relationships><Relationship Id="a" Type="http://x/calcChain" Target="calcChain.xml"/><Relationship Id="b" Type="http://x/styles" Target="styles.xml"/></Relationships>"#;
        assert_eq!(
            String::from_utf8_lossy(&without_calc_chain(rels)),
            r#"<Relationships><Relationship Id="b" Type="http://x/styles" Target="styles.xml"/></Relationships>"#
        );
    }

    #[test]
    fn a_relative_target_is_resolved_from_the_directory_of_the_workbook() {
        assert_eq!(
            resolve_target("worksheets/sheet1.xml"),
            "xl/worksheets/sheet1.xml"
        );
    }

    #[test]
    fn an_absolute_target_is_resolved_from_the_root() {
        assert_eq!(
            resolve_target("/xl/worksheets/sheet2.xml"),
            "xl/worksheets/sheet2.xml"
        );
    }

    #[test]
    fn a_target_with_a_parent_directory_leaves_the_directory_of_the_workbook() {
        assert_eq!(
            resolve_target("../customXml/item1.xml"),
            "customXml/item1.xml"
        );
    }

    #[test]
    fn a_target_with_a_current_directory_and_an_empty_segment_is_normalized() {
        assert_eq!(
            resolve_target("./worksheets//sheet3.xml"),
            "xl/worksheets/sheet3.xml"
        );
    }
}
