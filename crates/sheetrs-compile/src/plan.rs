//! What the compiled workbook keeps: the detection of the inputs and the outputs of a workbook
//! and the pruning of what no output depends on.

use sheetrs_calc::Dependencies;
use sheetrs_core::{CellPos, ValueRef, Workbook};

use crate::cells::CellSet;
use crate::manifest::{Input, Kind, Manifest, Output, VERSION};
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

fn kind_of(value: &ValueRef<'_>) -> Kind {
    match value {
        ValueRef::Number(_) => Kind::Number,
        ValueRef::Text(_) => Kind::Text,
        ValueRef::Bool(_) => Kind::Bool,
        ValueRef::Empty | ValueRef::Error(_) => Kind::Any,
    }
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
            .then(|| (pos, kind_of(&cell.value)))
        }));
        for (first, last, kind) in rectangles(constants) {
            inputs.push(Input {
                name: None,
                reference: Target::of(view.name(), first, last).to_string(),
                kind,
            });
        }
    }
    Ok(Manifest {
        version: VERSION,
        prune: true,
        sheets: workbook
            .sheets()
            .map(|view| view.name().to_owned())
            .collect(),
        inputs,
        outputs,
    })
}

/// The cells that the compiled workbook keeps for `manifest`: the outputs, the inputs and every
/// cell that an output reads, directly or through other formulas. A manifest that does not prune
/// keeps every cell, and so does a workbook where what a formula reads is not known from the
/// references it holds (`INDIRECT`, `OFFSET`, a formula whose text is not read).
pub(crate) fn keep(workbook: &Workbook, manifest: &Manifest) -> Result<Kept, Error> {
    if !manifest.prune {
        return Ok(Kept {
            cells: None,
            warnings: Vec::new(),
        });
    }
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
    loop {
        let cone = dependencies.cone_of(workbook, &std::mem::take(&mut seeds));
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
    set.seal();
    Ok(Kept {
        cells: Some(set),
        warnings,
    })
}
