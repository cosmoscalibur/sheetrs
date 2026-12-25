//! The validations, conditional formats and merged areas of the model that the cells of a paste
//! carry. The cells pasted over lose their validations and formats and take those of the cells they
//! come from. The formulas of a copied validation keep their text and those of a copied format move
//! with their cells, as the oracle writes them; a cut within a sheet makes both follow the cells it
//! moves, as the formulas of the validations and formats of the workbook do.

use std::mem::{Discriminant, discriminant};

use sheetrs_core::{
    CellPos, ConditionOperator, ConditionalEntry, ConditionalFormat, MAX_COLS, MAX_ROWS,
    Validation, Workbook,
};
use sheetrs_formula::ast::Expr;
use sheetrs_formula::{Context, Dialect, Relocation, parse_as_loaded, print, relocate, shift};

use crate::Error;
use crate::areas::Rectangle;
use crate::frame_cells::{Shift, coalesced, intersection, origin, without_formatted, without_rect};
use crate::texts::{rewrite_rules, rewritten};

/// What a rectangle of cells carries of the validations and conditional formats of its sheet, the
/// areas counted from its first cell.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub(crate) struct Rules {
    validations: Vec<Validation>,
    /// Each format with the cell of its sheet that its relative references are written from.
    formats: Vec<(ConditionalFormat, CellPos)>,
}

impl Rules {
    /// How many areas are carried, which each place of a paste writes again.
    pub(crate) fn len(&self) -> usize {
        let formats = self.formats.iter().map(|(format, _)| format.areas.len());
        self.validations
            .iter()
            .map(|rule| rule.areas.len())
            .chain(formats)
            .sum()
    }
}

/// What the cells from `first` to `last` of the sheet at `index` carry; nothing without a block.
/// `shift` writes the formulas of a format from the first cell that it keeps.
pub(crate) fn taken(
    workbook: &Workbook,
    index: usize,
    block: Option<Rectangle>,
    shift: &Shift<'_>,
) -> Rules {
    let Some((view, block)) = workbook.sheets().nth(index).zip(block) else {
        return Rules::default();
    };
    let from = |(first, last): Rectangle| {
        let relative = |pos: CellPos| CellPos {
            row: pos.row - block.0.row,
            col: pos.col - block.0.col,
        };
        (relative(first), relative(last))
    };
    let within = |areas: &[Rectangle]| -> Vec<Rectangle> {
        areas
            .iter()
            .filter_map(|area| intersection(*area, block))
            .collect()
    };
    let validations = view
        .validations()
        .iter()
        .filter_map(|rule| {
            let areas: Vec<Rectangle> = within(&rule.areas).into_iter().map(from).collect();
            (!areas.is_empty()).then(|| Validation {
                areas,
                ..rule.clone()
            })
        })
        .collect();
    let formats = view
        .conditional_formats()
        .iter()
        .filter_map(|format| {
            let kept = within(&format.areas);
            let base = origin(&kept)?;
            let mut carried = rebased(format, origin(&format.areas)?, base, shift);
            carried.areas = kept.into_iter().map(from).collect();
            Some((carried, base))
        })
        .collect();
    Rules {
        validations,
        formats,
    }
}

/// `format` with its formulas, written from `from`, written from `to`.
fn rebased(
    format: &ConditionalFormat,
    from: CellPos,
    to: CellPos,
    shift: &Shift<'_>,
) -> ConditionalFormat {
    let rows = i64::from(to.row) - i64::from(from.row);
    let columns = i64::from(to.col) - i64::from(from.col);
    let mut moved = format.clone();
    for entry in &mut moved.entries {
        for formula in entry.formulas_mut() {
            if !formula.is_empty() {
                *formula = shift(formula, rows, columns);
            }
        }
    }
    moved
}

/// The conditional formats of `held` once the cells of `hole` lose them; `None` when none covers
/// them.
pub(crate) fn formats_without(
    held: &[ConditionalFormat],
    hole: Rectangle,
    shift: &Shift<'_>,
) -> Option<Vec<ConditionalFormat>> {
    let covered = |format: &ConditionalFormat| {
        format
            .areas
            .iter()
            .any(|area| intersection(*area, hole).is_some())
    };
    if !held.iter().any(covered) {
        return None;
    }
    let left = held.iter().filter_map(|format| {
        if !covered(format) {
            return Some(format.clone());
        }
        let areas: Vec<Rectangle> = format
            .areas
            .iter()
            .flat_map(|area| without_formatted(*area, hole))
            .collect();
        let mut format = rebased(format, origin(&format.areas)?, origin(&areas)?, shift);
        format.areas = areas;
        Some(format)
    });
    Some(left.collect())
}

/// The conditional formats that the sheet whose formats are `held` has once those of `rules` are
/// placed in `places`, whose cells, the rectangle `filled`, lose the ones they have; `None` when
/// they stay as they are. `shift` moves the formulas of a format with its cells.
pub(crate) fn formats_placed(
    held: &[ConditionalFormat],
    rules: &Rules,
    (places, filled): (&[Rectangle], Rectangle),
    shift: &Shift<'_>,
    carried_shift: &Shift<'_>,
) -> Option<Vec<ConditionalFormat>> {
    let cleared = formats_without(held, filled, shift);
    if rules.formats.is_empty() {
        return cleared;
    }
    let mut out = cleared.unwrap_or_else(|| held.to_vec());
    for (format, base) in &rules.formats {
        let areas = placed_areas(&format.areas, places);
        let Some(to) = origin(&areas) else {
            continue;
        };
        let carried = rebased(format, *base, to, carried_shift);
        // A format of the sheet that does the same covers these cells too.
        // References that leave the sheet all read alike, so a format with one is like no other.
        let same = out.iter_mut().find(|other| {
            !lost(&carried)
                && shape(other) == shape(&carried)
                && origin(&other.areas).is_some_and(|from| {
                    let there = rebased(other, from, to, shift);
                    !lost(&there) && there.entries == carried.entries
                })
        });
        match same {
            Some(other) => {
                let mut all = other.areas.clone();
                all.extend(areas);
                let all = coalesced(all);
                if let (Some(before), Some(after)) = (origin(&other.areas), origin(&all)) {
                    *other = rebased(other, before, after, shift);
                }
                other.areas = all;
            }
            None => out.push(ConditionalFormat {
                areas: coalesced(areas),
                ..carried
            }),
        }
    }
    Some(out)
}

/// The entries of `format` without their formulas, to compare before those are moved.
fn shape(
    format: &ConditionalFormat,
) -> Vec<(Discriminant<ConditionalEntry>, Option<ConditionOperator>)> {
    format
        .entries
        .iter()
        .map(|entry| {
            let operator = match entry {
                ConditionalEntry::Condition { operator, .. } => Some(*operator),
                _ => None,
            };
            (discriminant(entry), operator)
        })
        .collect()
}

/// Whether a formula of `format` has a reference that left the sheet.
fn lost(format: &ConditionalFormat) -> bool {
    format.entries.iter().any(|entry| {
        matches!(entry, ConditionalEntry::Condition { first, second, .. }
            if first.contains("#REF!") || second.contains("#REF!"))
    })
}

/// `areas`, counted from the first cell of a block, in each of `places`, cut to it.
fn placed_areas(areas: &[Rectangle], places: &[Rectangle]) -> Vec<Rectangle> {
    places
        .iter()
        .flat_map(|&(corner, end)| {
            let at = move |pos: CellPos| CellPos {
                row: corner.row + pos.row,
                col: corner.col + pos.col,
            };
            areas.iter().filter_map(move |&(first, last)| {
                intersection((at(first), at(last)), (corner, end))
            })
        })
        .collect()
}

/// The smallest rectangle that holds all of `places`.
pub(crate) fn bounds(places: &[Rectangle]) -> Option<Rectangle> {
    places.iter().copied().reduce(|(low, high), (first, last)| {
        let low = CellPos {
            row: low.row.min(first.row),
            col: low.col.min(first.col),
        };
        let high = CellPos {
            row: high.row.max(last.row),
            col: high.col.max(last.col),
        };
        (low, high)
    })
}

/// Puts the validations of `rules`, as [`taken`] gives them, at each of `places` of the sheet at
/// `dest`, the repeats that fill one rectangle, whose cells lose the ones they have. A cut gives in
/// `cut` how it moves its cells, and whether the formulas of the workbook follow them: they do
/// while the workbook is as the cut left it. The formulas of `rules` are left as the cut has them.
pub(crate) fn put(
    workbook: &mut Workbook,
    rules: &mut Rules,
    dest: usize,
    places: &[Rectangle],
    cut: Option<(Relocation, bool)>,
) -> Result<(), Error> {
    if let Some((moved, follow)) = cut {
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
        if follow {
            rewrite_rules(workbook, context, &|expression, sheet| {
                relocate(expression, &sheets, sheet, sheet, moved)
            })?;
        }
        if moved.from_sheet == dest {
            let dialect = crate::texts::dialect(workbook);
            rewrite_formulas(rules, dialect, context, &|expression| {
                relocate(expression, &sheets, dest, dest, moved)
            });
        }
    }
    let Some(filled) = bounds(places) else {
        return Ok(());
    };
    remove(workbook, dest, filled)?;
    let Some(view) = workbook.sheets().nth(dest) else {
        return Ok(());
    };
    if rules.validations.is_empty() {
        return Ok(());
    }
    let mut held = view.validations().to_vec();
    for rule in rules.validations.clone() {
        let areas = placed_areas(&rule.areas, places);
        if areas.is_empty() {
            continue;
        }
        // A rule that the sheet has already covers these cells too.
        let same = held.iter_mut().find(|other| says_the_same(other, &rule));
        match same {
            Some(other) => {
                other.areas.extend(areas);
                other.areas = coalesced(std::mem::take(&mut other.areas));
            }
            None => held.push(Validation {
                areas: coalesced(areas),
                ..rule
            }),
        }
    }
    Ok(workbook.set_validations(dest, held)?)
}

/// Whether `other` accepts what `rule` does in every cell, whatever their areas: they are alike,
/// and their formulas read the same cells from the base of `rule`.
fn says_the_same(other: &Validation, rule: &Validation) -> bool {
    let rows = i64::from(rule.base.row) - i64::from(other.base.row);
    let columns = i64::from(rule.base.col) - i64::from(other.base.col);
    let context = Context {
        names: &[],
        sheets: None,
    };
    let from_base = |formula: &str| {
        parse_as_loaded(formula, Dialect::Ooxml, context).map_or_else(
            |_| formula.to_owned(),
            |expression| print(&shift(&expression, rows, columns), Dialect::Ooxml),
        )
    };
    let mut moved = other.clone();
    moved.areas.clone_from(&rule.areas);
    moved.base = rule.base;
    if rows != 0 || columns != 0 {
        moved.first = from_base(&moved.first);
        moved.second = from_base(&moved.second);
    }
    moved == *rule
}

/// Writes again, with `change`, the formulas of `rules`.
pub(crate) fn rewrite_formulas(
    rules: &mut Rules,
    dialect: Dialect,
    context: Context<'_>,
    change: &dyn Fn(&Expr) -> Expr,
) {
    let validations = rules
        .validations
        .iter_mut()
        .flat_map(|rule| [&mut rule.first, &mut rule.second]);
    let conditions = rules
        .formats
        .iter_mut()
        .flat_map(|(format, _)| &mut format.entries)
        .flat_map(ConditionalEntry::formulas_mut);
    for formula in validations.chain(conditions) {
        if let Some(text) = rewritten(formula, dialect, context, change) {
            *formula = text;
        }
    }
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
            rule.areas = coalesced(left);
        }
    }
    held.retain(|rule| !rule.areas.is_empty());
    Ok(workbook.set_validations(index, held)?)
}

/// The merged areas of the sheet at `index` whose first cell `block` holds, counted from its
/// first cell; they are not grown to the block.
pub(crate) fn taken_merges(
    workbook: &Workbook,
    index: usize,
    block: Option<Rectangle>,
) -> Vec<Rectangle> {
    let Some((view, block)) = workbook.sheets().nth(index).zip(block) else {
        return Vec::new();
    };
    let from = |pos: CellPos| CellPos {
        row: pos.row - block.0.row,
        col: pos.col - block.0.col,
    };
    view.merged_areas()
        .iter()
        .filter(|(first, _)| intersection((*first, *first), block).is_some())
        .map(|&(first, last)| (from(first), from(last)))
        .collect()
}

/// Puts `merges`, as [`taken_merges`] gives them, at each of `places` of the sheet at `dest`,
/// where those that the sheet has stay.
pub(crate) fn put_merges(
    workbook: &mut Workbook,
    merges: &[Rectangle],
    dest: usize,
    places: &[Rectangle],
) -> Result<(), Error> {
    if merges.is_empty() {
        return Ok(());
    }
    let areas = places.iter().flat_map(|&(corner, end)| {
        // An area whose end would fall outside the sheet is left out, as in the XML.
        let at = move |pos: CellPos| {
            Some(CellPos {
                row: Some(corner.row + pos.row).filter(|row| *row < MAX_ROWS)?,
                col: Some(corner.col + pos.col).filter(|col| *col < MAX_COLS)?,
            })
        };
        merges
            .iter()
            .filter_map(move |&(first, last)| at(first).zip(at(last)))
            .filter(move |(first, _)| intersection((*first, *first), (corner, end)).is_some())
    });
    Ok(workbook.add_merged_areas(dest, areas)?)
}

/// Takes from the sheet at `index` the merged areas whose first cell `hole` holds.
pub(crate) fn remove_merges(
    workbook: &mut Workbook,
    index: usize,
    hole: Rectangle,
) -> Result<(), Error> {
    let gone = |first: CellPos| intersection((first, first), hole).is_some();
    let held = workbook
        .sheets()
        .nth(index)
        .is_some_and(|view| view.merged_areas().iter().any(|(first, _)| gone(*first)));
    if held {
        workbook.remove_merged_areas(index, gone)?;
    }
    Ok(())
}
