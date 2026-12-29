//! What the compiled workbook keeps: the detection of the inputs and the outputs of a workbook
//! and the pruning of what no output depends on.

use std::collections::BTreeSet;

use sheetrs_calc::{Dependencies, Reach};
use sheetrs_core::{CellPos, FormulaRef, MAX_COLS, MAX_ROWS, SheetView, ValueRef, Workbook};
use sheetrs_formula::ast::{Function, Kind};
use sheetrs_formula::{Context, Dialect, parse_as_loaded, parse_name_as_loaded, visit};

use crate::cells::CellSet;
use crate::manifest::{Entries, Manifest, Names, Pairs, VERSION, named_ranges};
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

/// The entries for the rectangles `targets`: every rectangle by its reference, and every named range of the workbook that
/// overlaps one of them by its name with its definition. A named range of the inputs holds no formula, since an input
/// does not.
fn entries_of(workbook: &Workbook, targets: &[Target], inputs: bool) -> Entries {
    let overlaps = |sheet: usize, range: &Target| {
        targets.iter().any(|target| {
            target
                .sheet_index(workbook)
                .is_ok_and(|index| index == sheet)
                && target.first.row <= range.last.row
                && range.first.row <= target.last.row
                && target.first.col <= range.last.col
                && range.first.col <= target.last.col
        })
    };
    let holds_formula = |sheet: usize, range: &Target| {
        workbook.sheets().nth(sheet).is_some_and(|view| {
            view.cells_in(range.first, range.last)
                .any(|(_, cell)| cell.formula.is_some())
        })
    };
    let named: Vec<(String, String)> = named_ranges(workbook)
        .into_iter()
        .filter(|(_, range, sheet)| {
            overlaps(*sheet, range) && !(inputs && holds_formula(*sheet, range))
        })
        .map(|(name, range, _)| (name, range.to_string()))
        .collect();
    Entries {
        names: if named.is_empty() {
            Names::default()
        } else {
            Names::Defined(Pairs(named))
        },
        refs: targets.iter().map(Target::to_string).collect(),
        ..Entries::default()
    }
}

/// The rectangles of the cells with a formula of the sheet `view`.
fn formula_rectangles(view: &SheetView<'_>) -> Vec<Target> {
    let formulas = column_runs(
        view.cells_by_column()
            .filter(|(_, cell)| cell.formula.is_some())
            .map(|(pos, _)| (pos, ())),
    );
    rectangles(formulas)
        .into_iter()
        .map(|(first, last, ())| Target::of(view.name(), first, last))
        .collect()
}

fn manifest_of(workbook: &Workbook, inputs: &[Target], outputs: &[Target]) -> Manifest {
    Manifest {
        version: VERSION,
        inputs: entries_of(workbook, inputs, true),
        outputs: entries_of(workbook, outputs, false),
        locale: None,
        now: None,
        seed: None,
        all: false,
    }
}

/// The manifest of [`detect`] without its inputs, for an execution that is given no values: it
/// reads no dependencies.
#[must_use]
pub fn detect_outputs(workbook: &Workbook) -> Manifest {
    let outputs: Vec<Target> = workbook
        .sheets()
        .flat_map(|view| formula_rectangles(&view))
        .collect();
    manifest_of(workbook, &[], &outputs)
}

/// The inputs and the outputs of `workbook` when nothing is declared: every cell with a formula
/// is an output, and every constant that a formula reads, directly or through other formulas, is
/// an input, and so is a blank cell that a formula names by itself (`=A1+1` with `A1` empty). When
/// a formula in the cone reads cells that its text does not name (`INDIRECT`, `OFFSET`, a text that
/// is not read) any constant may be read, and every constant is an input. A rectangle of
/// neighbouring cells is one entry.
///
/// # Errors
///
/// None today; the signature leaves room for workbooks that cannot be read.
pub fn detect(workbook: &Workbook) -> Result<Manifest, Error> {
    let dependencies = Dependencies::of(workbook);
    let mut reads = CellSet::new();
    let mut blanks: BTreeSet<(usize, u32, u32)> = BTreeSet::new();
    let mut outputs = Vec::new();
    let mut extents = Vec::new();
    for (index, view) in workbook.sheets().enumerate() {
        let formulas = formula_rectangles(&view);
        if formulas.is_empty() {
            continue;
        }
        if let Some((first, last)) = view.extent() {
            extents.push((index, first, last));
        }
        outputs.extend(formulas);
    }
    // One walk over the formulas of every sheet visits a shared precedent once.
    let cone = dependencies.cone_of(workbook, &extents);
    let any_constant = cone.reach != Reach::default();
    for area in &cone.areas {
        reads.add(area.sheets, area.rows, area.columns);
        if area.sheets.0 == area.sheets.1
            && area.rows.0 == area.rows.1
            && area.columns.0 == area.columns.1
        {
            blanks.insert((area.sheets.0, area.columns.0, area.rows.0));
        }
    }
    reads.seal();
    let mut inputs = Vec::new();
    for (index, view) in workbook.sheets().enumerate() {
        let mut cells: BTreeSet<(u32, u32)> = view
            .cells_by_column()
            .filter(|(pos, cell)| {
                cell.formula.is_none()
                    && !matches!(cell.value, ValueRef::Empty)
                    && (any_constant || reads.contains(index, *pos))
            })
            .map(|(pos, _)| (pos.col, pos.row))
            .collect();
        // A blank cell that a formula names by itself is where a value can be put in.
        for (sheet, col, row) in &blanks {
            let pos = CellPos {
                row: *row,
                col: *col,
            };
            let in_array = view.array_areas().iter().any(|(first, last)| {
                (first.row..=last.row).contains(row) && (first.col..=last.col).contains(col)
            });
            if *sheet == index
                && !in_array
                && view.get(pos).is_none_or(|cell| {
                    cell.formula.is_none() && matches!(cell.value, ValueRef::Empty)
                })
            {
                cells.insert((*col, *row));
            }
        }
        let constants = column_runs(
            cells
                .into_iter()
                .map(|(col, row)| (CellPos { row, col }, ())),
        );
        for (first, last, ()) in rectangles(constants) {
            inputs.push(Target::of(view.name(), first, last));
        }
    }
    Ok(manifest_of(workbook, &inputs, &outputs))
}

/// What the formulas that stay and the defined names ask of the workbook besides the values of
/// the cells they read and the cells they name as places.
#[derive(Default, Clone, Copy)]
struct Sees {
    /// A call counts the sheets of the workbook (`SHEETS()` with no argument, `INFO`).
    all_sheets: bool,
    /// A defined name looks at whether cells hold a formula or at what formula they hold
    /// (`ISFORMULA`, `FORMULA`). The cone does not follow names into the places they name, so no
    /// cell can be said to stay for it.
    names_probe_formulas: bool,
}

impl Sees {
    fn join(&mut self, other: Self) {
        self.all_sheets |= other.all_sheets;
        self.names_probe_formulas |= other.names_probe_formulas;
    }
}

/// The text of a formula or of a name as the parser takes it in the grammar of the workbook.
fn body_of(text: &str, dialect: Dialect) -> &str {
    match dialect {
        Dialect::Ooxml => text,
        Dialect::OpenFormula => text.strip_prefix("of:=").unwrap_or(text),
    }
}

/// Whether `text` holds `word` in any case, which is a cheap way to leave out the formulas that
/// cannot call a function before the parser reads them.
fn mentions(text: &str, word: &str) -> bool {
    text.as_bytes()
        .windows(word.len())
        .any(|window| window.eq_ignore_ascii_case(word.as_bytes()))
}

/// The calls of the expression `text` that ask more than the values of cells, found by the
/// parser, so that every spelling of a function (`_xlfn.FORMULATEXT`, `FORMULA`) is the one call
/// and text in quotes or in the name of a sheet is not a call. A text that the parser does not
/// read calls nothing: it is an error value. `name` tells that `text` is the expression of a
/// defined name.
fn sees(text: &str, dialect: Dialect, context: Context<'_>, name: bool) -> Sees {
    let mut found = Sees::default();
    if !name && !["SHEETS", "INFO"].iter().any(|word| mentions(text, word)) {
        return found;
    }
    let body = body_of(text, dialect);
    let parsed = if name {
        parse_name_as_loaded(body, dialect, context)
    } else {
        parse_as_loaded(body, dialect, context)
    };
    let Ok(expression) = parsed else {
        return found;
    };
    visit(&expression, &mut |kind| {
        if let Kind::Call {
            function: Function::Known(function),
            arguments,
            ..
        } = kind
        {
            match function.as_str() {
                "SHEETS" => {
                    found.all_sheets |= arguments
                        .iter()
                        .all(|argument| matches!(argument.value.kind, Kind::Missing));
                }
                "INFO" => found.all_sheets = true,
                "ISFORMULA" | "FORMULA" => found.names_probe_formulas |= name,
                _ => {}
            }
        }
    });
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
    let dialect = dialect_of(workbook);
    let names: Vec<&str> = workbook
        .names()
        .iter()
        .map(|name| name.name.as_str())
        .collect();
    let sheets: Vec<&str> = workbook.sheets().map(|view| view.name()).collect();
    let context = Context {
        names: &names,
        sheets: Some(&sheets),
    };
    let mut found = Sees::default();
    for name in workbook.names() {
        found.join(sees(&name.expression, dialect, context, true));
    }
    each_formula(workbook, Some(set), |text| {
        found.join(sees(text, dialect, context, false));
    });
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
    let sheets: Vec<&str> = workbook.sheets().map(|view| view.name()).collect();
    let context = Context {
        names: &names,
        sheets: Some(&sheets),
    };
    let mut found = false;
    let mut look = |text: &str| {
        let body = match dialect {
            Dialect::Ooxml => text,
            Dialect::OpenFormula => text.strip_prefix("of:=").unwrap_or(text),
        };
        if found {
            return;
        }
        if let Ok(expression) = parse_as_loaded(body, dialect, context) {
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
/// The cells that a formula of the cone only names for their place (`ROW`, `COLUMN`, `ROWS`,
/// `COLUMNS`, `ISFORMULA`, `FORMULA`) stay as well, with the formula they hold. An `OFFSET` of the
/// cone keeps whole the sheets of the reference it starts from. A workbook where a formula of the
/// cone calls `INDIRECT`, or `OFFSET` from what no sheet bounds, or where a defined name looks at
/// formulas, keeps every cell and every sheet. A call that counts the sheets
/// (`SHEETS()`, `INFO`) keeps every sheet.
///
/// When a formula of the cone looks at where the sheets are, or at anything else that its
/// references do not tell (`SHEET`, `ROW`, a volatile function), every sheet before the last one
/// that stays stays too, so that the sheets that stay keep their position.
pub(crate) fn keep(workbook: &Workbook, manifest: &Manifest) -> Result<Kept, Error> {
    let dependencies = Dependencies::of(workbook);
    let mut set = CellSet::new();
    let mut seeds: Vec<(usize, CellPos, CellPos)> = Vec::new();
    for (_, target) in manifest.outputs.places()? {
        let sheet = target.sheet_index(workbook)?;
        set.add(
            (sheet, sheet),
            (target.first.row, target.last.row),
            (target.first.col, target.last.col),
        );
        seeds.push((sheet, target.first, target.last));
    }
    for (_, target) in manifest.inputs.places()? {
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
    let mut whole_sheets = BTreeSet::new();
    loop {
        let cone = dependencies.cone_of(workbook, &std::mem::take(&mut seeds));
        opaque |= cone.opaque;
        // A cell that a formula only names for its place (`ROW`, `ROWS`, `ISFORMULA`, `FORMULA`) stays
        // with the formula it holds, and so does its sheet; what that formula reads does not.
        for area in cone.areas.iter().chain(&cone.places) {
            set.add(area.sheets, area.rows, area.columns);
        }
        let Reach::Sheets(offset_sheets) = cone.reach else {
            warnings.push(
                "a formula reads cells through INDIRECT, or through OFFSET from what no sheet \
                 bounds: every cell is kept"
                    .to_owned(),
            );
            return Ok(Kept {
                cells: None,
                warnings,
            });
        };
        // `OFFSET` may read any cell of the sheet it starts in, so that sheet stays whole, with
        // what its formulas read.
        for sheet in offset_sheets {
            if whole_sheets.insert(sheet) {
                let last = CellPos {
                    row: MAX_ROWS - 1,
                    col: MAX_COLS - 1,
                };
                set.add((sheet, sheet), (0, last.row), (0, last.col));
                seeds.push((sheet, CellPos { row: 0, col: 0 }, last));
            }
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
    if seen.names_probe_formulas {
        warnings.push(
            "a defined name looks at whether cells hold formulas (ISFORMULA, FORMULA), which the \
             cells it names do not tell: every cell is kept"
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
