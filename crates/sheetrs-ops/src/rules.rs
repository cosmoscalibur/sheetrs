//! The validations of the model that the cells of a paste carry: the cells pasted over lose theirs
//! and take those of the cells they come from. A copied formula keeps its text, as the oracle writes
//! it; a cut within a sheet also makes the carried ones follow the cells it moves. The formulas of
//! the validations and conditional formats of the workbook follow a cut as those of cells do.

use sheetrs_core::{CellPos, Validation, Workbook};
use sheetrs_formula::ast::Expr;
use sheetrs_formula::{Context, Dialect, Relocation, relocate};

use crate::Error;
use crate::areas::Rectangle;
use crate::frame_cells::{intersection, without_rect};
use crate::texts::{rewrite_rules, rewritten};

/// The validations of the sheet at `index` over the cells from `first` to `last`, their areas cut
/// to those cells and counted from `first`; none without a block.
pub(crate) fn taken(
    workbook: &Workbook,
    index: usize,
    block: Option<Rectangle>,
) -> Vec<Validation> {
    let Some((view, block)) = workbook.sheets().nth(index).zip(block) else {
        return Vec::new();
    };
    let from = |pos: CellPos| CellPos {
        row: pos.row - block.0.row,
        col: pos.col - block.0.col,
    };
    view.validations()
        .iter()
        .filter_map(|rule| {
            let areas: Vec<Rectangle> = rule
                .areas
                .iter()
                .filter_map(|area| intersection(*area, block))
                .map(|(first, last)| (from(first), from(last)))
                .collect();
            (!areas.is_empty()).then(|| Validation {
                areas,
                ..rule.clone()
            })
        })
        .collect()
}

/// Puts `rules`, as [`taken`] gives them, at each of `places` of the sheet at `dest`, the repeats
/// that fill one rectangle, whose cells lose the ones they have. A cut gives in `cut` how it moves
/// its cells.
pub(crate) fn put(
    workbook: &mut Workbook,
    mut rules: Vec<Validation>,
    dest: usize,
    places: &[Rectangle],
    cut: Option<Relocation>,
) -> Result<(), Error> {
    if let Some(moved) = cut {
        let sheets: Vec<String> = workbook
            .sheets()
            .map(|view| view.name().to_owned())
            .collect();
        let sheets: Vec<&str> = sheets.iter().map(String::as_str).collect();
        let names: Vec<String> = workbook
            .names()
            .iter()
            .map(|name| name.name.clone())
            .collect();
        let names: Vec<&str> = names.iter().map(String::as_str).collect();
        let context = Context {
            names: &names,
            sheets: Some(&sheets),
        };
        rewrite_rules(workbook, context, &|expression, sheet| {
            relocate(expression, &sheets, sheet, sheet, moved)
        })?;
        if moved.from_sheet == dest {
            let dialect = crate::texts::dialect(workbook);
            rewrite_formulas(&mut rules, dialect, context, &|expression| {
                relocate(expression, &sheets, dest, dest, moved)
            });
        }
    }
    let Some(filled) = places.iter().copied().reduce(|(low, high), (first, last)| {
        let low = CellPos {
            row: low.row.min(first.row),
            col: low.col.min(first.col),
        };
        let high = CellPos {
            row: high.row.max(last.row),
            col: high.col.max(last.col),
        };
        (low, high)
    }) else {
        return Ok(());
    };
    remove(workbook, dest, filled)?;
    let Some(view) = workbook.sheets().nth(dest) else {
        return Ok(());
    };
    if rules.is_empty() {
        return Ok(());
    }
    let mut held = view.validations().to_vec();
    for rule in rules {
        let areas: Vec<Rectangle> = places
            .iter()
            .flat_map(|&(corner, end)| {
                let at = move |pos: CellPos| CellPos {
                    row: corner.row + pos.row,
                    col: corner.col + pos.col,
                };
                rule.areas.iter().filter_map(move |&(first, last)| {
                    intersection((at(first), at(last)), (corner, end))
                })
            })
            .collect();
        if areas.is_empty() {
            continue;
        }
        // A rule that the sheet has already covers these cells too.
        let same = held.iter_mut().find(|other| {
            **other
                == Validation {
                    areas: other.areas.clone(),
                    ..rule.clone()
                }
        });
        match same {
            Some(other) => {
                other.areas.extend(areas);
                other.areas = joined(std::mem::take(&mut other.areas));
            }
            None => held.push(Validation {
                areas: joined(areas),
                ..rule
            }),
        }
    }
    Ok(workbook.set_validations(dest, held)?)
}

/// Writes again, with `change`, the formulas of `rules`.
pub(crate) fn rewrite_formulas(
    rules: &mut [Validation],
    dialect: Dialect,
    context: Context<'_>,
    change: &dyn Fn(&Expr) -> Expr,
) {
    for rule in rules {
        for formula in [&mut rule.first, &mut rule.second] {
            if let Some(text) = rewritten(formula, dialect, context, change) {
                *formula = text;
            }
        }
    }
}

/// `areas`, which do not overlap, joined where they touch with the same rows or columns, in the
/// order in which the oracle writes them: by the row and then the column of their first cell.
fn joined(mut areas: Vec<Rectangle>) -> Vec<Rectangle> {
    areas.sort_unstable_by_key(|(first, last)| (first.col, last.col, first.row));
    areas.dedup_by(|next, held| {
        let touches =
            next.0.col == held.0.col && next.1.col == held.1.col && next.0.row <= held.1.row + 1;
        if touches {
            held.1.row = held.1.row.max(next.1.row);
        }
        touches
    });
    areas.sort_unstable_by_key(|(first, last)| (first.row, last.row, first.col));
    areas.dedup_by(|next, held| {
        let touches =
            next.0.row == held.0.row && next.1.row == held.1.row && next.0.col <= held.1.col + 1;
        if touches {
            held.1.col = held.1.col.max(next.1.col);
        }
        touches
    });
    areas.sort_unstable_by_key(|(first, _)| (first.row, first.col));
    areas
}

/// Takes the validations of the sheet at `index` from the cells of `hole`.
pub(crate) fn remove(workbook: &mut Workbook, index: usize, hole: Rectangle) -> Result<(), Error> {
    let Some(view) = workbook.sheets().nth(index) else {
        return Ok(());
    };
    let covered = |rule: &Validation| {
        rule.areas
            .iter()
            .any(|area| intersection(*area, hole).is_some())
    };
    if !view.validations().iter().any(covered) {
        return Ok(());
    }
    let mut held = view.validations().to_vec();
    for rule in &mut held {
        if covered(rule) {
            let left = rule
                .areas
                .iter()
                .flat_map(|area| without_rect(*area, hole))
                .collect();
            rule.areas = joined(left);
        }
    }
    held.retain(|rule| !rule.areas.is_empty());
    Ok(workbook.set_validations(index, held)?)
}
