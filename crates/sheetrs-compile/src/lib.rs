//! The compiler of a workbook: it turns a workbook into a smaller one that calculates.
//!
//! The compiled workbook is the workbook as it is once opened and calculated: its cells hold
//! their results and the dependencies between its formulas come with it, so that a run only puts
//! in the inputs that change and calculates what depends on them.
//!
//! A [`Manifest`] says which cells are the inputs and which are the outputs. Without one the
//! compiler [`detect`]s them: every cell with a formula is an output and every constant a formula
//! reads is an input. Either way the workbook is pruned to what the outputs depend on. The result
//! is a [`Payload`]: the manifest, the compiled form of the workbook and, when asked, the original
//! workbook. A [`Program`] loads a payload, takes inputs, calculates what depends on the ones that
//! changed and gives the outputs, or, with the original workbook, a whole workbook with the inputs put in.

mod cells;
mod data;
mod error;
mod manifest;
mod model;
mod now;
mod payload;
mod plan;
mod run;
mod target;

pub use data::{Data, Document, Scalar, Values};
pub use error::Error;
pub use manifest::{Entries, Manifest, Names, Pairs, VERSION as MANIFEST_VERSION};
pub use model::{Counts, VERSION as MODEL_VERSION, decode, encode};
pub use now::Now;
pub use payload::{
    Book, BookFormat, Payload, Section, VERSION as PAYLOAD_VERSION, WASM_SECTION, artifact, locate,
    payload_of, trailer,
};
pub use plan::{detect, detect_outputs};
pub use run::{
    Program, RunOptions, macro_warning, read_book, read_outputs, reference_run, run_workbook,
    write_book,
};
pub use sheetrs_calc::Report as Calculation;
pub use sheetrs_calc::{Clock, Offset};
pub use sheetrs_core::SecurityWarning;
pub use target::Target;

use sheetrs_core::Workbook;

/// What the compilation did.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Report {
    /// The cells of the workbook, those that the compiled form keeps and its formulas.
    pub counts: Counts,
    /// The size of the compiled form before it is compressed.
    pub model_bytes: usize,
    /// The size of the dependencies before they are compressed.
    pub graph_bytes: usize,
    /// Why the compiler kept more than the manifest asks, and what the calculation of the compilation warned of.
    pub warnings: Vec<String>,
    /// The macro warning of the workbook, when a formula that stays calls a macro; a workbook
    /// whose pruning leaves no such formula gives none.
    pub security_warning: Option<SecurityWarning>,
}

/// A compiled workbook and what the compilation did.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Compiled {
    /// What an artifact carries.
    pub payload: Payload,
    /// What the compilation did.
    pub report: Report,
}

/// Compiles `workbook` as [`compile_at`] does, at the moment that the manifest gives.
///
/// # Errors
///
/// As [`compile_at`].
pub fn compile(
    workbook: &mut Workbook,
    manifest: Option<&Manifest>,
    book: Option<Book>,
) -> Result<Compiled, Error> {
    compile_at(workbook, manifest, book, None)
}

/// Compiles `workbook`: it is calculated as `LibreOffice` calculates a workbook it opens, at the
/// moment `now` gives (the one of the manifest, or the local clock, when it is `None`), and what is kept of it is
/// that state, with the dependencies of its formulas.
///
/// The manifest of the payload keeps `now` unresolved, so that the compiled form reads the clock again in each run
/// unless `now` is a timestamp or a serial date. With no `manifest` the inputs and outputs are detected. The
/// workbook is pruned to the cells and the sheets that the outputs depend on. `book` is the original file, which the
/// artifact carries when it is given.
///
/// # Errors
///
/// [`Error::NoSuchSheet`] when the manifest names a sheet the workbook does not have,
/// [`Error::InputIsFormula`] for an input that holds a formula, [`Error::SharedFormula`] when a
/// shared formula cannot be written out and [`Error::Calculation`] when the calculation fails.
pub fn compile_at(
    workbook: &mut Workbook,
    manifest: Option<&Manifest>,
    book: Option<Book>,
    now: Option<Now>,
) -> Result<Compiled, Error> {
    let resolved = manifest
        .map(|declared| declared.resolve(workbook))
        .transpose()?;
    let manifest = resolved.as_ref();
    let mut all = manifest.is_some_and(|declared| declared.all);
    if let Some(seed) = manifest.and_then(|declared| declared.seed) {
        workbook.set_environment(sheetrs_core::Environment {
            seed: Some(seed),
            ..workbook.environment().clone()
        });
    }
    // A locale changes every text and number a formula reads or shows, so the values that the
    // file cached are calculated again.
    if let Some(tag) = manifest.and_then(|declared| declared.locale.as_deref()) {
        let locale = sheetrs_core::Locale::from_tag(tag)
            .map_err(|error| Error::Manifest(error.to_string()))?;
        workbook.set_overrides(sheetrs_core::Overrides {
            locale: Some(locale),
            ..workbook.overrides().clone()
        });
        all = true;
    }
    let now = now.or_else(|| manifest.and_then(|declared| declared.now));
    let clock = now.unwrap_or(Now::Local).clock(workbook.date_system())?;
    let calculation =
        sheetrs_calc::recalculate(workbook, sheetrs_calc::Options { now: clock, all })?;
    let workbook: &Workbook = workbook;
    let mut manifest = match manifest {
        Some(manifest) => manifest.clone(),
        None => detect(workbook)?,
    };
    manifest.now = now;
    // The full calculation is of the compilation: a run of the compiled form calculates what its inputs change.
    manifest.all = false;
    manifest.check()?;
    for (_, target) in manifest.inputs.places()? {
        let sheet = target.sheet_index(workbook)?;
        let view = workbook.sheets().nth(sheet);
        let holds_formula = view.is_some_and(|view| {
            view.cells_in(target.first, target.last)
                .any(|(_, cell)| cell.formula.is_some())
        });
        if holds_formula {
            return Err(Error::InputIsFormula(target.to_string()));
        }
    }
    for (_, target) in manifest.outputs.places()? {
        target.sheet_index(workbook)?;
    }
    // An artifact that carries the file writes the whole workbook, so nothing is pruned from the
    // compiled form: a pruned cell would keep, in the book written, the value it had in the file.
    let kept = if book.is_some() {
        plan::Kept {
            cells: None,
            warnings: Vec::new(),
        }
    } else {
        plan::keep(workbook, &manifest)?
    };
    let security_warning = if plan::uses_macro(workbook, kept.cells.as_ref()) {
        workbook.security_warning()
    } else {
        None
    };
    let mut warnings = kept.warnings;
    warnings.extend(calculation.warnings);
    warnings.extend(error_cells_warning(workbook, kept.cells.as_ref()));
    let (model, counts) = encode(workbook, kept.cells.as_ref())?;
    let model_bytes = model.len();
    // The dependencies are those of the workbook that the compiled form holds.
    let graph = sheetrs_calc::Dependencies::of(&decode(&model)?).to_bytes();
    Ok(Compiled {
        report: Report {
            counts,
            model_bytes,
            graph_bytes: graph.len(),
            warnings,
            security_warning,
        },
        payload: Payload {
            manifest: manifest.to_json()?.into_bytes(),
            model,
            graph: Some(graph),
            book,
        },
    })
}

/// The warning for the cells that stay and hold an error value, which the compiled workbook gives
/// as they are: how many they are and where the first is.
fn error_cells_warning(workbook: &Workbook, kept: Option<&cells::CellSet>) -> Option<String> {
    let mut count = 0_usize;
    let mut first = None;
    for (sheet, view) in workbook.sheets().enumerate() {
        for (pos, cell) in view.cells_by_column() {
            if matches!(cell.value, sheetrs_core::ValueRef::Error(_))
                && kept.is_none_or(|set| set.contains(sheet, pos))
            {
                count += 1;
                first.get_or_insert_with(|| Target::of(view.name(), pos, pos).to_string());
            }
        }
    }
    first.map(|place| format!("{count} cells that stay hold an error value, the first at {place}"))
}

/// Shorthand for loading the workbook of a [`Program`] from bytes of an artifact's payload.
///
/// # Errors
///
/// As [`Payload::from_bytes`] and [`Program::load`].
pub fn load(payload: &[u8]) -> Result<Program, Error> {
    Program::load(&Payload::from_bytes(payload)?)
}

/// The workbook that a compiled form holds, for tests and tools that look at what was kept.
///
/// # Errors
///
/// As [`decode`].
pub fn workbook_of(payload: &Payload) -> Result<Workbook, Error> {
    decode(&payload.model)
}
