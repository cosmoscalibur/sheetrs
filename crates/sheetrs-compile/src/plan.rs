//! What the compiled workbook keeps: the detection of the inputs and the outputs of a workbook
//! and the pruning of what no output depends on.

use sheetrs_calc::Dependencies;
use sheetrs_core::{CellPos, FormulaRef, ValueRef, Workbook};
use sheetrs_formula::ast::{Function, Kind};
use sheetrs_formula::{Context, Dialect, parse, visit};

use crate::cells::CellSet;
use crate::manifest::{Input, Manifest, Output, VERSION};
use crate::model::dialect_of;
use crate::{Error, Target};

/// The cells that survive the compilation, with what the compiler found worth saying.
pub(crate) struct Kept {
    /// The cells that stay; `None` keeps them all.
    pub cells: Option<CellSet>,
    /// Why the compiler kept more than the manifest asks.
    pub warnings: Vec<String>,
}

/// Joins runs of cells in a column, each as the column, the first and last row and a label, into
/// rectangles: runs of the same rows and label in neighbouring columns are one rectangle.
fn rectangles<L: Ord + Copy>(mut runs: Vec<(u32, u32, u32, L)>) -> Vec<(CellPos, CellPos, L)> {
    // column, first row, last row, label -> sorted by rows, label and column
    runs.sort_unstable_by_key(|&(col, first, last, label)| (first, last, label, col));
    let mut found: Vec<(CellPos, CellPos, L)> = Vec::new();
    for (col, first, last, label) in runs {
        if let Some(previous) = found.last_mut()
            && previous.0.row == first
            && previous.1.row == last
            && previous.2 == label
            && previous.1.col + 1 == col
        {
            previous.1.col = col;
            continue;
        }
        found.push((
            CellPos { row: first, col },
            CellPos { row: last, col },
            label,
        ));
    }
    // Reading order: by column of the first cell, then by row.
    found.sort_unstable_by_key(|(first, last, label)| (first.col, first.row, last.col, *label));
    found
}

/// The runs of consecutive rows of one column.
fn column_runs<L: Ord + Copy>(
    cells: impl Iterator<Item = (CellPos, L)>,
) -> Vec<(u32, u32, u32, L)> {
    let mut runs: Vec<(u32, u32, u32, L)> = Vec::new();
    for (pos, label) in cells {
        match runs.last_mut() {
            Some(run) if run.0 == pos.col && run.2 + 1 == pos.row && run.3 == label => {
                run.2 = pos.row;
            }
            _ => runs.push((pos.col, pos.row, pos.row, label)),
        }
    }
    runs
}

/// The inputs and the outputs of `workbook` when nothing is declared: every cell with a formula
/// is an output, and every constant that a formula reads, directly or through other formulas, is
/// an input. A rectangle of neighbouring cells is one entry.
///
/// # Errors
///
/// None today; the signature leaves room for workbooks that cannot be read.
pub fn detect(workbook: &Workbook) -> Result<Manifest, Error> {
    let dependencies = Dependencies::of(workbook);
    let mut reads = CellSet::new();
    let mut outputs = Vec::new();
    for (index, view) in workbook.sheets().enumerate() {
        let formulas = column_runs(
            view.cells_by_column()
                .filter(|(_, cell)| cell.formula.is_some())
                .map(|(pos, _)| (pos, ())),
        );
        if formulas.is_empty() {
            continue;
        }
        if let Some((first, last)) = view.extent() {
            let cone = dependencies.cone(workbook, index, first, last);
            for area in &cone.areas {
                reads.add(area.sheets, area.rows, area.columns);
            }
        }
        for (first, last, ()) in rectangles(formulas) {
            outputs.push(Output {
                name: None,
                reference: Target::of(view.name(), first, last).to_string(),
            });
        }
    }
    reads.seal();
    let mut inputs = Vec::new();
    for (index, view) in workbook.sheets().enumerate() {
        let constants = column_runs(view.cells_by_column().filter_map(|(pos, cell)| {
            (cell.formula.is_none()
                && !matches!(cell.value, ValueRef::Empty)
                && reads.contains(index, pos))
            .then_some((pos, ()))
        }));
        for (first, last, ()) in rectangles(constants) {
            inputs.push(Input {
                name: None,
                reference: Target::of(view.name(), first, last).to_string(),
            });
        }
    }
    Ok(Manifest {
        version: VERSION,
        inputs,
        outputs,
    })
}

/// What a formula text asks of the workbook besides the values of its references.
#[derive(Default, Clone, Copy)]
struct Sees {
    /// It counts the sheets of the workbook (`SHEETS()` with no argument, `INFO`).
    all_sheets: bool,
    /// It looks at whether other cells hold a formula or at their properties (`ISFORMULA`,
    /// `FORMULA`, `CELL`), which no value that the cone reads tells.
    places: bool,
}

impl Sees {
    fn join(&mut self, other: Self) {
        self.all_sheets |= other.all_sheets;
        self.places |= other.places;
    }
}

/// The calls in `text` that look at more than the values of cells, by the exact name of the
/// function. Text in quotes is skipped.
fn sees(text: &str) -> Sees {
    let bytes = text.as_bytes();
    let mut found = Sees::default();
    let mut at = 0;
    while at < bytes.len() {
        let byte = bytes[at];
        if byte == b'"' || byte == b'\'' {
            at += 1;
            while at < bytes.len() {
                if bytes[at] == byte {
                    if bytes.get(at + 1) == Some(&byte) {
                        at += 1;
                    } else {
                        break;
                    }
                }
                at += 1;
            }
            at += 1;
        } else if byte.is_ascii_alphanumeric() || byte == b'_' || byte == b'.' {
            let start = at;
            while at < bytes.len()
                && (bytes[at].is_ascii_alphanumeric() || bytes[at] == b'_' || bytes[at] == b'.')
            {
                at += 1;
            }
            let mut open = at;
            while bytes.get(open) == Some(&b' ') {
                open += 1;
            }
            if bytes.get(open) == Some(&b'(') {
                let name = text[start..at].rsplit('.').next().unwrap_or_default();
                match name.to_ascii_uppercase().as_str() {
                    "SHEETS" => {
                        let mut inner = open + 1;
                        while bytes.get(inner) == Some(&b' ') {
                            inner += 1;
                        }
                        found.all_sheets |= bytes.get(inner) == Some(&b')');
                    }
                    "INFO" => found.all_sheets = true,
                    "ISFORMULA" | "FORMULA" | "CELL" => found.places = true,
                    _ => {}
                }
            }
        } else {
            at += 1;
        }
    }
    found
}

/// Calls `visit` with the text of every formula of `workbook` that stays: those of the cells of `set`, or
/// all of them when it is `None`. A cell of a shared group gives the text of the anchor.
fn each_formula(workbook: &Workbook, set: Option<&CellSet>, mut visit: impl FnMut(&str)) {
    for (sheet, view) in workbook.sheets().enumerate() {
        for (pos, cell) in view.cells_by_column() {
            let Some(formula) = cell.formula else {
                continue;
            };
            if set.is_some_and(|set| !set.contains(sheet, pos)) {
                continue;
            }
            let text = match formula {
                FormulaRef::Text(text) => Some(text),
                FormulaRef::Shared { index } => view
                    .shared_anchor(index)
                    .and_then(|anchor| view.get(anchor))
                    .and_then(|cell| match cell.formula {
                        Some(FormulaRef::Text(text)) => Some(text),
                        _ => None,
                    }),
            };
            if let Some(text) = text {
                visit(text);
            }
        }
    }
}

/// What the formulas that stay and the defined names ask of the workbook.
fn what_stays_sees(workbook: &Workbook, set: &CellSet) -> Sees {
    let mut found = Sees::default();
    for name in workbook.names() {
        found.join(sees(&name.expression));
    }
    each_formula(workbook, Some(set), |text| found.join(sees(text)));
    found
}

/// Whether a formula that stays (those of the cells of `set`, or all of them when it is `None`) calls a
/// function that `LibreOffice` does not have, which in a workbook that holds macro code is a call to a
/// macro. A workbook without macro code uses none.
pub(crate) fn uses_macro(workbook: &Workbook, set: Option<&CellSet>) -> bool {
    if workbook.macro_modules().is_empty() {
        return false;
    }
    let dialect = dialect_of(workbook);
    let names: Vec<&str> = workbook
        .names()
        .iter()
        .map(|name| name.name.as_str())
        .collect();
    let mut found = false;
    let mut look = |text: &str| {
        let body = match dialect {
            Dialect::Ooxml => text,
            Dialect::OpenFormula => text.strip_prefix("of:=").unwrap_or(text),
        };
        if found {
            return;
        }
        if let Ok(expression) = parse(body, dialect, Context { names: &names }) {
            visit(&expression, &mut |kind| {
                found |= matches!(
                    kind,
                    Kind::Call {
                        function: Function::UserDefined(_) | Function::Unknown(_),
                        ..
                    }
                );
            });
        }
    };
    for name in workbook.names() {
        look(&name.expression);
    }
    each_formula(workbook, set, look);
    found
}

/// The cells that the compiled workbook keeps for `manifest`: the outputs, the inputs and every
/// cell that an output reads, directly or through other formulas; a sheet with none of them goes.
/// A workbook where what a formula reads is not known from the references it holds (`INDIRECT`,
/// `OFFSET`, a formula whose text is not read) keeps every cell and every sheet, and so does a
/// formula that looks at whether other cells hold formulas or at their properties (`ISFORMULA`,
/// `FORMULA`, `CELL`). A formula that counts the sheets (`SHEETS()`, `INFO`) keeps every sheet.
///
/// When a formula of the cone looks at where the sheets are, or at anything else that its
/// references do not tell (`SHEET`, `ROW`, a volatile function), every sheet before the last one
/// that stays stays too, so that the sheets that stay keep their position.
pub(crate) fn keep(workbook: &Workbook, manifest: &Manifest) -> Result<Kept, Error> {
    let dependencies = Dependencies::of(workbook);
    let mut set = CellSet::new();
    let mut seeds: Vec<(usize, CellPos, CellPos)> = Vec::new();
    for output in &manifest.outputs {
        let target = Target::parse(&output.reference)?;
        let sheet = target.sheet_index(workbook)?;
        set.add(
            (sheet, sheet),
            (target.first.row, target.last.row),
            (target.first.col, target.last.col),
        );
        seeds.push((sheet, target.first, target.last));
    }
    for input in &manifest.inputs {
        let target = Target::parse(&input.reference)?;
        let sheet = target.sheet_index(workbook)?;
        set.add(
            (sheet, sheet),
            (target.first.row, target.last.row),
            (target.first.col, target.last.col),
        );
    }
    let mut warnings = Vec::new();
    let mut done_arrays = std::collections::HashSet::new();
    let mut opaque = false;
    loop {
        let cone = dependencies.cone_of(workbook, &std::mem::take(&mut seeds));
        opaque |= cone.opaque;
        let unknown_reads = cone.unknown_reads;
        for area in &cone.areas {
            set.add(area.sheets, area.rows, area.columns);
        }
        if unknown_reads {
            warnings.push(
                "a formula reads cells through INDIRECT or OFFSET, or its text is not read: \
                 every cell is kept"
                    .to_owned(),
            );
            return Ok(Kept {
                cells: None,
                warnings,
            });
        }
        set.seal();
        // An array formula stays whole, and what it reads stays with it.
        for (sheet, view) in workbook.sheets().enumerate() {
            for (first, last) in view.array_areas() {
                if set.touches(sheet, *first, *last)
                    && done_arrays.insert((sheet, first.row, first.col))
                {
                    set.add((sheet, sheet), (first.row, last.row), (first.col, last.col));
                    seeds.push((sheet, *first, *last));
                }
            }
        }
        if seeds.is_empty() {
            break;
        }
    }
    let seen = what_stays_sees(workbook, &set);
    if seen.places {
        warnings.push(
            "a formula looks at whether cells hold formulas or at their properties \
             (ISFORMULA, FORMULA, CELL): every cell is kept"
                .to_owned(),
        );
        return Ok(Kept {
            cells: None,
            warnings,
        });
    }
    if seen.all_sheets {
        set.pin_through(workbook.sheets().len().saturating_sub(1));
    } else if opaque
        && let Some(last) = (0..workbook.sheets().len())
            .rev()
            .find(|sheet| set.uses(*sheet))
    {
        set.pin_through(last);
    }
    set.seal();
    Ok(Kept {
        cells: Some(set),
        warnings,
    })
}
