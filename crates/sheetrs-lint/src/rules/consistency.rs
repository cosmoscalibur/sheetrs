//! `excelint/inconsistent-reference`: the analysis of `ExceLint` over each block of a sheet.

use std::collections::{BTreeMap, HashMap, HashSet};

use sheetrs_core::{CellPos, MAX_COLS, MAX_ROWS, ValueRef, Workbook};
use sheetrs_formula::ast::{Area, Cell, Expr, Function, Kind, Reference};

use crate::excelint::{self, Grid};
use crate::formulas;
use crate::groups::text;
use crate::{Config, FormulaCell, Rule, RuleId, Scope, Severity, Violation};

/// The most cells of a block that the analysis reads; a larger block is reported as not analysed.
const MOST_CELLS: usize = 4_000_000;

/// What a cell contributes to the fingerprint of the cells around it: the sum of the offsets of the cells that its
/// formula reads (columns, rows, whether another sheet) and whether the formula types a number; a number typed in a
/// cell is `(0, 0, 0, 1)`, a text `(0, 0, 0, -1)` and a blank `(0, 0, 0, 0)`.
type Fingerprint = (i64, i64, i64, i64);

/// A cell of a sheet with its fingerprint, whether it holds a formula and whether that is an aggregate.
type Entry = (CellPos, Fingerprint, bool, bool);

/// The functions whose formulas are aggregates: a formula that only reads cells and combines them is expected to
/// differ from its neighbours.
pub(super) const AGGREGATES: &[&str] = &[
    "SUM", "AVERAGE", "COUNT", "COUNTA", "MAX", "MIN", "PRODUCT", "SUBTOTAL", "MEDIAN",
];

/// `excelint/inconsistent-reference`: a block of formulas that differs from the cells next to it in the way they read the sheet, so that
/// making it read as its neighbours do would make the block more regular. One violation for each proposed fix, in
/// the order of the analysis, until the cells pointed at are the `excelint_share` of the block; a weakness. A
/// formula that the model cannot read counts as a blank, and the aggregates (`SUM`, `AVERAGE`...) are not proposed.
/// A block (rows and columns that hold a cell, between whole blank rows and columns) of more than the most cells
/// that the analysis reads is one observation.
#[derive(Default)]
pub struct InconsistentFormula {
    /// The names of the sheets, by index.
    names: Vec<String>,
    /// The fingerprint of each formula that the model reads, and whether it is an aggregate.
    formulas_by_cell: HashMap<(usize, u32, u32), (Fingerprint, bool)>,
}

impl Rule for InconsistentFormula {
    fn id(&self) -> RuleId {
        "excelint/inconsistent-reference"
    }

    fn ids(&self) -> Vec<RuleId> {
        vec![
            "excelint/inconsistent-reference",
            "excelint/inconsistent-sheet",
            "excelint/inconsistent-constant",
        ]
    }

    fn reads_formulas(&self) -> bool {
        true
    }

    fn check(&mut self, workbook: &Workbook, _: &Config, _: &mut Vec<Violation>) {
        self.names = workbook
            .sheets()
            .map(|view| view.name().to_owned())
            .collect();
    }

    fn check_formula(&mut self, formula: &FormulaCell<'_>, _: &Config, _: &mut Vec<Violation>) {
        let Some(tree) = formula.tree else {
            return;
        };
        let (sheet, pos) = (formula.sheet, formula.pos);
        self.formulas_by_cell.insert(
            (sheet, pos.row, pos.col),
            (
                fingerprint(tree, pos, &self.names[sheet]),
                is_aggregate(tree),
            ),
        );
    }

    fn finish(&mut self, workbook: &Workbook, config: &Config, found: &mut Vec<Violation>) {
        let formulas_by_cell = std::mem::take(&mut self.formulas_by_cell);
        self.names.clear();
        for (sheet, view) in workbook.sheets().enumerate() {
            let mut cells: Vec<(CellPos, Fingerprint, bool, bool)> = Vec::new();
            for (pos, cell) in view.cells() {
                if cell.formula.is_some() {
                    let (key, aggregate) = formulas_by_cell
                        .get(&(sheet, pos.row, pos.col))
                        .copied()
                        .unwrap_or(((0, 0, 0, 0), false));
                    cells.push((pos, key, true, aggregate));
                } else {
                    let content = match cell.value {
                        ValueRef::Number(_) => 1,
                        ValueRef::Text(_) => -1,
                        _ => 0,
                    };
                    cells.push((pos, (0, 0, 0, content), false, false));
                }
            }
            analyse(sheet, &cells, config.of(view.name()), found);
        }
    }
}

/// The blocks of `cells`, one after the other: the used rows and columns in runs, each pair of runs a block.
fn analyse(sheet: usize, cells: &[Entry], config: &Config, found: &mut Vec<Violation>) {
    let runs = |used: HashSet<u32>| -> Vec<(u32, u32)> {
        let mut sorted: Vec<u32> = used.into_iter().collect();
        sorted.sort_unstable();
        let mut runs: Vec<(u32, u32)> = Vec::new();
        for value in sorted {
            match runs.last_mut() {
                Some(last) if last.1 + 1 == value => last.1 = value,
                _ => runs.push((value, value)),
            }
        }
        runs
    };
    let row_runs = runs(cells.iter().map(|cell| cell.0.row).collect());
    let col_runs = runs(cells.iter().map(|cell| cell.0.col).collect());
    let run_of = |runs: &[(u32, u32)], value: u32| runs.partition_point(|run| run.1 < value);
    let mut blocks: BTreeMap<(usize, usize), Vec<&Entry>> = BTreeMap::new();
    for cell in cells {
        blocks
            .entry((run_of(&row_runs, cell.0.row), run_of(&col_runs, cell.0.col)))
            .or_default()
            .push(cell);
    }
    let mut candidates: Vec<Candidate> = Vec::new();
    let mut analysed_cells = 0_usize;
    for ((row_run, col_run), inside) in blocks {
        if inside.iter().filter(|cell| cell.2).count() < 2 {
            continue;
        }
        let ((top, bottom), (left, right)) = (row_runs[row_run], col_runs[col_run]);
        analysed_cells += block(
            sheet,
            (top, left, bottom, right),
            &inside,
            &mut candidates,
            found,
        );
    }
    emit_fixes(sheet, analysed_cells, candidates, config, found);
}

/// A fix of a block, ready to be ranked with the ones of the other blocks of the sheet.
struct Candidate {
    rule: RuleId,
    score: f64,
    cells: usize,
    message: String,
}

/// Reports the best candidates of a sheet, one for each source, until the cells they point at are the share of the
/// analysed cells of the sheet that the configuration allows, as the paper counts it: over the sheet and not over a
/// block.
fn emit_fixes(
    sheet: usize,
    analysed_cells: usize,
    mut candidates: Vec<Candidate>,
    config: &Config,
    found: &mut Vec<Violation>,
) {
    candidates.sort_by(|a, b| b.score.total_cmp(&a.score));
    let allowed = (f64::from(u32::try_from(analysed_cells).unwrap_or(u32::MAX))
        * config.excelint_share)
        .max(1.0);
    let mut pointed = 0.0;
    for candidate in candidates.into_iter().take(config.excelint_most_fixes) {
        if pointed >= allowed {
            break;
        }
        pointed += f64::from(u32::try_from(candidate.cells).unwrap_or(u32::MAX));
        found.push(Violation {
            rule: candidate.rule,
            scope: Scope::Sheet(sheet),
            severity: Severity::Weakness,
            message: candidate.message,
        });
    }
}

fn block(
    sheet: usize,
    (top, left, bottom, right): (u32, u32, u32, u32),
    cells: &[&Entry],
    candidates: &mut Vec<Candidate>,
    found: &mut Vec<Violation>,
) -> usize {
    let rows = (bottom - top + 1) as usize;
    let cols = (right - left + 1) as usize;
    let place = |first: (usize, usize), last: (usize, usize)| {
        text(
            CellPos {
                row: top + u32::try_from(first.0).unwrap_or(0),
                col: left + u32::try_from(first.1).unwrap_or(0),
            },
            CellPos {
                row: top + u32::try_from(last.0).unwrap_or(0),
                col: left + u32::try_from(last.1).unwrap_or(0),
            },
        )
    };
    if rows.saturating_mul(cols) > MOST_CELLS {
        found.push(Violation {
            rule: "excelint/inconsistent-reference",
            scope: Scope::Sheet(sheet),
            severity: Severity::Observation,
            message: format!(
                "Block {} is too large to analyse for inconsistent formulas.",
                place((0, 0), (rows - 1, cols - 1))
            ),
        });
        return 0;
    }
    let blank: Fingerprint = (0, 0, 0, 0);
    let mut ids: HashMap<Fingerprint, u32> = HashMap::new();
    let mut table: Vec<(Fingerprint, bool, bool)> = Vec::new();
    let mut id_of = |key: Fingerprint, formula: bool, aggregate: bool| -> u32 {
        *ids.entry(key).or_insert_with(|| {
            table.push((key, formula, aggregate));
            u32::try_from(table.len() - 1).unwrap_or(u32::MAX)
        })
    };
    let blank_id = id_of(blank, false, false);
    let mut grid = Grid {
        rows,
        cols,
        ids: vec![blank_id; rows * cols],
    };
    for (pos, key, formula, aggregate) in cells.iter().map(|cell| **cell) {
        let at = (pos.row - top) as usize * cols + (pos.col - left) as usize;
        grid.ids[at] = if formula {
            // A formula never shares an id with a constant of the same numbers.
            id_of(key, true, aggregate)
        } else {
            id_of(key, false, false)
        };
    }
    let regions = excelint::regions(&grid);
    let fixes = excelint::fixes(
        &grid,
        &regions,
        &|id| table[id as usize].1,
        &|id| table[id as usize].2,
        &|a, b| {
            let (a, b) = (table[a as usize].0, table[b as usize].0);
            let squares = [a.0 - b.0, a.1 - b.1, a.2 - b.2, a.3 - b.3]
                .iter()
                .map(|difference| {
                    let difference = f64::from(i32::try_from(*difference).unwrap_or(i32::MAX));
                    difference * difference
                })
                .sum::<f64>();
            libm::sqrt(squares).max(1.0)
        },
    );
    collect_fixes((top, left), fixes, &|id| table[id as usize].0, candidates);
    rows * cols
}

/// Turns the fixes of a block into candidates, one for each source; `origin` is the first row and column of the block.
fn collect_fixes(
    origin: (u32, u32),
    fixes: Vec<excelint::Fix>,
    fingerprint_of: &dyn Fn(u32) -> Fingerprint,
    candidates: &mut Vec<Candidate>,
) {
    let place = |first: (usize, usize), last: (usize, usize)| {
        text(
            CellPos {
                row: origin.0 + u32::try_from(first.0).unwrap_or(0),
                col: origin.1 + u32::try_from(first.1).unwrap_or(0),
            },
            CellPos {
                row: origin.0 + u32::try_from(last.0).unwrap_or(0),
                col: origin.1 + u32::try_from(last.1).unwrap_or(0),
            },
        )
    };
    let mut reported: HashSet<(usize, usize, usize, usize)> = HashSet::new();
    for fix in fixes {
        let source = (
            fix.source.top,
            fix.source.left,
            fix.source.bottom,
            fix.source.right,
        );
        if !reported.insert(source) {
            continue;
        }
        let (own, next) = (fingerprint_of(fix.source.id), fingerprint_of(fix.target.id));
        let (rule, what) = if own.2 != next.2 {
            ("excelint/inconsistent-sheet", "read another sheet, unlike")
        } else if own.3 != next.3 {
            (
                "excelint/inconsistent-constant",
                "type a number, unlike (or do not type one, unlike)",
            )
        } else {
            ("excelint/inconsistent-reference", "read other cells than")
        };
        candidates.push(Candidate {
            rule,
            score: fix.score,
            cells: (source.2 - source.0 + 1) * (source.3 - source.1 + 1),
            message: format!(
                "Formulas in range {} {what} the ones next to them; the formulas in range {} are expected \
                 here.",
                place((source.0, source.1), (source.2, source.3)),
                place(
                    (fix.target.top, fix.target.left),
                    (fix.target.bottom, fix.target.right)
                )
            ),
        });
    }
}

/// The fingerprint of a formula in the cell `at` of the sheet called `own`.
fn fingerprint(expression: &Expr, at: CellPos, own: &str) -> Fingerprint {
    let mut total: Fingerprint = (0, 0, 0, 0);
    let mut constant = 0;
    formulas::walk(expression, &mut |node| match &node.kind {
        Kind::Number(_) => constant = 1,
        Kind::Reference(reference) => {
            let (dx, dy, dz) = offsets(reference, at, own);
            total.0 += dx;
            total.1 += dy;
            total.2 += dz;
        }
        _ => {}
    });
    total.3 = constant;
    total
}

/// The sum of the offsets of the cells that a reference covers, as the formula at `at` reads them: from the cell
/// itself when the axis is relative and from the corner of the sheet when it is absolute, and one for each cell of
/// another sheet.
fn offsets(reference: &Reference, at: CellPos, own: &str) -> (i64, i64, i64) {
    let (first, last) = match reference.area {
        Area::Cell(cell) => (cell, cell),
        Area::Range(a, b) => (a, b),
        Area::Columns(a, b) => (
            Cell {
                col: a,
                row: sheetrs_core::AxisRef {
                    index: 0,
                    absolute: true,
                },
            },
            Cell {
                col: b,
                row: sheetrs_core::AxisRef {
                    index: MAX_ROWS - 1,
                    absolute: true,
                },
            },
        ),
        Area::Rows(a, b) => (
            Cell {
                col: sheetrs_core::AxisRef {
                    index: 0,
                    absolute: true,
                },
                row: a,
            },
            Cell {
                col: sheetrs_core::AxisRef {
                    index: MAX_COLS - 1,
                    absolute: true,
                },
                row: b,
            },
        ),
    };
    let axis = |a: sheetrs_core::AxisRef, b: sheetrs_core::AxisRef, own_index: u32| {
        let (low, high) = (
            i64::from(a.index.min(b.index)),
            i64::from(a.index.max(b.index)),
        );
        let count = high - low + 1;
        let base = if a.absolute && b.absolute {
            0
        } else {
            i64::from(own_index)
        };
        ((low + high) * count / 2 - base * count, count)
    };
    let (sum_columns, columns) = axis(first.col, last.col, at.col);
    let (sum_rows, rows) = axis(first.row, last.row, at.row);
    let other_sheet = reference
        .sheets
        .as_ref()
        .is_some_and(|sheets| sheets.last.is_some() || !sheets.first.eq_ignore_ascii_case(own));
    (
        sum_columns * rows,
        sum_rows * columns,
        if other_sheet { rows * columns } else { 0 },
    )
}

/// Whether the formula is an aggregate: a call of one of the aggregating functions whose arguments are only
/// references and numbers.
fn is_aggregate(expression: &Expr) -> bool {
    match &expression.kind {
        Kind::Group(inner, _) => is_aggregate(inner),
        Kind::Call {
            function: Function::Known(name),
            arguments,
            ..
        } => {
            AGGREGATES.contains(&name.as_str())
                && arguments.iter().all(|argument| {
                    matches!(
                        argument.value.kind,
                        Kind::Reference(_) | Kind::Number(_) | Kind::Missing
                    )
                })
        }
        _ => false,
    }
}

#[cfg(test)]
mod tests {
    use sheetrs_core::{Cell, CellPos, Formula, Value};

    use super::*;
    use crate::Linter;

    fn messages(formulas: &[(u32, &str)]) -> Vec<String> {
        let mut workbook = Workbook::new();
        let mut sheet = workbook.sheet_builder("Data");
        for (row, text) in formulas {
            sheet
                .set(
                    CellPos { row: *row, col: 1 },
                    &Cell {
                        value: Value::Number(0.0),
                        formula: Some(Formula::Text((*text).to_owned())),
                        stale: false,
                    },
                )
                .expect("cell");
        }
        sheet.finish();
        Linter::default()
            .lint(&workbook)
            .violations()
            .iter()
            .filter(|violation| violation.rule.starts_with("excelint/"))
            .map(|violation| violation.message.clone())
            .collect()
    }

    #[test]
    fn a_formula_that_reads_another_row_is_pointed_at() {
        let mut rows: Vec<(u32, String)> = (0..12)
            .map(|row| (row, format!("A{}*2", row + 1)))
            .collect();
        rows[6].1 = "A1*2".to_owned();
        let borrowed: Vec<(u32, &str)> = rows
            .iter()
            .map(|(row, text)| (*row, text.as_str()))
            .collect();
        let found = messages(&borrowed);
        assert_eq!(found.len(), 1);
    }

    #[test]
    fn a_formula_that_reads_another_row_is_pointed_at_by_its_range() {
        let mut rows: Vec<(u32, String)> = (0..12)
            .map(|row| (row, format!("A{}*2", row + 1)))
            .collect();
        rows[6].1 = "A1*2".to_owned();
        let borrowed: Vec<(u32, &str)> = rows
            .iter()
            .map(|(row, text)| (*row, text.as_str()))
            .collect();
        let found = messages(&borrowed);
        assert!(
            found.first().is_some_and(|message| message
                .starts_with("Formulas in range B7 read other cells than the ones next to them;")),
            "{found:?}"
        );
    }

    fn run(formulas: &[(u32, String)]) -> Vec<(RuleId, String)> {
        let mut workbook = Workbook::new();
        workbook.sheet_builder("Other").finish();
        let mut sheet = workbook.sheet_builder("Data");
        for (row, text) in formulas {
            sheet
                .set(
                    CellPos { row: *row, col: 1 },
                    &Cell {
                        value: Value::Number(0.0),
                        formula: Some(Formula::Text(text.clone())),
                        stale: false,
                    },
                )
                .expect("cell");
        }
        sheet.finish();
        Linter::default()
            .lint(&workbook)
            .violations()
            .iter()
            .filter(|violation| violation.rule.starts_with("excelint/"))
            .map(|violation| (violation.rule, violation.message.clone()))
            .collect()
    }

    fn column(odd: &str) -> Vec<(u32, String)> {
        (0..12)
            .map(|row| {
                let text = if row == 6 {
                    odd.to_owned()
                } else {
                    format!("ABS(A{})", row + 1)
                };
                (row, text)
            })
            .collect()
    }

    #[test]
    fn a_formula_that_reads_another_sheet_is_told_by_its_sheet() {
        assert_eq!(
            run(&column("ABS(Other!A1)")),
            [(
                "excelint/inconsistent-sheet",
                "Formulas in range B7 read another sheet, unlike the ones next to them; the formulas in range B1:B6 are expected here."
                    .to_owned()
            )]
        );
    }

    #[test]
    fn a_formula_with_a_constant_the_others_lack_is_told_by_its_constant() {
        assert_eq!(
            run(&column("ABS(A7)+5")),
            [(
                "excelint/inconsistent-constant",
                "Formulas in range B7 type a number, unlike (or do not type one, unlike) the ones next to them; the formulas in range B1:B6 are expected here."
                    .to_owned()
            )]
        );
    }

    #[test]
    fn a_column_that_reads_another_sheet_or_adds_a_constant_throughout_is_not_pointed_at() {
        for text in ["ABS(Other!A{})", "ABS(A{})+5"] {
            let rows: Vec<(u32, String)> = (0..12)
                .map(|row| (row, text.replace("{}", &(row + 1).to_string())))
                .collect();
            assert_eq!(run(&rows), [], "{text}");
        }
    }

    #[test]
    fn formulas_that_read_alike_are_not_pointed_at() {
        let rows: Vec<(u32, String)> = (0..12)
            .map(|row| (row, format!("A{}*2", row + 1)))
            .collect();
        let borrowed: Vec<(u32, &str)> = rows
            .iter()
            .map(|(row, text)| (*row, text.as_str()))
            .collect();
        assert_eq!(messages(&borrowed), Vec::<String>::new());
    }
}
