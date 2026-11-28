//! The analysis of `ExceLint` (Barowy, Berger and Zorn, OOPSLA 2018) over a grid of fingerprints: the sheet is cut
//! into rectangles of one fingerprint by the cuts that lower the normalised Shannon entropy most, adjacent
//! rectangles of one fingerprint are merged, and the rectangles that would lower the entropy of the sheet by
//! taking the fingerprint of a neighbour are proposed as fixes, best first.

use std::collections::HashMap;

/// A rectangle of cells, both ends included, and the fingerprint they share.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) struct Region {
    pub top: usize,
    pub left: usize,
    pub bottom: usize,
    pub right: usize,
    pub id: u32,
}

impl Region {
    fn size(&self) -> usize {
        (self.bottom - self.top + 1) * (self.right - self.left + 1)
    }
}

/// The fingerprints of a block of cells, by row.
pub(crate) struct Grid {
    pub rows: usize,
    pub cols: usize,
    pub ids: Vec<u32>,
}

impl Grid {
    fn at(&self, row: usize, col: usize) -> u32 {
        self.ids[row * self.cols + col]
    }
}

/// A count as a float. A block of cells has far fewer than `u32::MAX` of them, and the count of a larger one is
/// capped, which only changes the order of fixes in a block that is already refused.
fn float(count: usize) -> f64 {
    f64::from(u32::try_from(count).unwrap_or(u32::MAX))
}

/// The entropy of a distribution of `counts` over `total` cells, divided by the entropy of `total` different cells
/// so that it is between 0 and 1; one cell, or none, has none.
fn entropy(counts: impl Iterator<Item = usize>, total: usize) -> f64 {
    if total <= 1 {
        return 0.0;
    }
    let total = float(total);
    let sum: f64 = counts
        .filter(|count| *count > 0)
        .map(|count| {
            let p = float(count) / total;
            p * libm::log(p)
        })
        .sum();
    -sum / libm::log(total)
}

/// The rectangles of one fingerprint that cover `grid`, cut from the top down and merged.
pub(crate) fn regions(grid: &Grid) -> Vec<Region> {
    let mut found = Vec::new();
    cut(
        grid,
        Region {
            top: 0,
            left: 0,
            bottom: grid.rows - 1,
            right: grid.cols - 1,
            id: 0,
        },
        &mut found,
    );
    merge(found)
}

/// Splits `area` where the sum of the entropies of the two halves is least, until each half has one fingerprint.
fn cut(grid: &Grid, area: Region, found: &mut Vec<Region>) {
    let mut counts: HashMap<u32, usize> = HashMap::new();
    for row in area.top..=area.bottom {
        for col in area.left..=area.right {
            *counts.entry(grid.at(row, col)).or_default() += 1;
        }
    }
    if counts.len() == 1 {
        found.push(Region {
            id: grid.at(area.top, area.left),
            ..area
        });
        return;
    }
    let local: HashMap<u32, usize> = counts
        .keys()
        .copied()
        .enumerate()
        .map(|(index, id)| (id, index))
        .collect();
    let totals: Vec<usize> = {
        let mut totals = vec![0; local.len()];
        for (id, count) in &counts {
            totals[local[id]] = *count;
        }
        totals
    };
    let best = best_cut(grid, area, &local, &totals);
    let (first, second) = match best {
        (true, at) => (
            Region { bottom: at, ..area },
            Region {
                top: at + 1,
                ..area
            },
        ),
        (false, at) => (
            Region { right: at, ..area },
            Region {
                left: at + 1,
                ..area
            },
        ),
    };
    cut(grid, first, found);
    cut(grid, second, found);
}

/// The cut of `area` with the least entropy in both halves: whether it is between rows, and the last line of the
/// first half.
fn best_cut(
    grid: &Grid,
    area: Region,
    local: &HashMap<u32, usize>,
    totals: &[usize],
) -> (bool, usize) {
    let mut best = (f64::INFINITY, true, area.top);
    for by_rows in [true, false] {
        let (from, to) = if by_rows {
            (area.top, area.bottom)
        } else {
            (area.left, area.right)
        };
        let cross = if by_rows {
            area.right - area.left + 1
        } else {
            area.bottom - area.top + 1
        };
        let mut before = vec![0_usize; totals.len()];
        let mut cells_before = 0;
        let all = (area.bottom - area.top + 1) * (area.right - area.left + 1);
        for line in from..to {
            for other in 0..cross {
                let id = if by_rows {
                    grid.at(line, area.left + other)
                } else {
                    grid.at(area.top + other, line)
                };
                before[local[&id]] += 1;
            }
            cells_before += cross;
            let after = totals.iter().zip(&before).map(|(all, before)| all - before);
            let score =
                entropy(before.iter().copied(), cells_before) + entropy(after, all - cells_before);
            if score < best.0 {
                best = (score, by_rows, line);
            }
        }
    }
    (best.1, best.2)
}

/// Merges rectangles of one fingerprint that touch along a whole side, until none do.
fn merge(mut regions: Vec<Region>) -> Vec<Region> {
    loop {
        let mut merged = false;
        'search: for first in 0..regions.len() {
            for second in first + 1..regions.len() {
                if let Some(union) = join(&regions[first], &regions[second]) {
                    regions[first] = union;
                    regions.swap_remove(second);
                    merged = true;
                    break 'search;
                }
            }
        }
        if !merged {
            return regions;
        }
    }
}

/// The rectangle that two regions of one fingerprint make when they share a whole side.
fn join(a: &Region, b: &Region) -> Option<Region> {
    if a.id != b.id {
        return None;
    }
    let same_columns = a.left == b.left && a.right == b.right;
    let same_rows = a.top == b.top && a.bottom == b.bottom;
    let stacked = same_columns && (a.bottom + 1 == b.top || b.bottom + 1 == a.top);
    let side_by_side = same_rows && (a.right + 1 == b.left || b.right + 1 == a.left);
    (stacked || side_by_side).then(|| Region {
        top: a.top.min(b.top),
        left: a.left.min(b.left),
        bottom: a.bottom.max(b.bottom),
        right: a.right.max(b.right),
        id: a.id,
    })
}

/// A region that would lower the entropy of the sheet by taking the fingerprint of the region next to it.
#[derive(Debug, Clone, Copy, PartialEq)]
pub(crate) struct Fix {
    pub source: Region,
    pub target: Region,
    pub score: f64,
}

/// The fixes of `regions`, best first. Only regions of formulas (`is_formula`) are sources and targets, and a
/// source whose formulas are aggregates (`is_aggregate`) is left as it is, because an aggregate is expected to
/// differ from its neighbours. The distance between two fingerprints is `distance`, which is at least 1.
pub(crate) fn fixes(
    regions: &[Region],
    cells: usize,
    is_formula: &dyn Fn(u32) -> bool,
    is_aggregate: &dyn Fn(u32) -> bool,
    distance: &dyn Fn(u32, u32) -> f64,
) -> Vec<Fix> {
    let mut counts: HashMap<u32, usize> = HashMap::new();
    for region in regions {
        *counts.entry(region.id).or_default() += region.size();
    }
    let before = entropy(counts.values().copied(), cells);
    let mut found = Vec::new();
    for source in regions
        .iter()
        .filter(|region| is_formula(region.id) && !is_aggregate(region.id))
    {
        for target in regions {
            if target.id == source.id
                || !is_formula(target.id)
                || join(
                    source,
                    &Region {
                        id: source.id,
                        ..*target
                    },
                )
                .is_none()
            {
                continue;
            }
            let mut after = counts.clone();
            let moved = source.size();
            if let Some(count) = after.get_mut(&source.id) {
                *count -= moved;
            }
            *after.entry(target.id).or_default() += moved;
            let change = entropy(after.values().copied(), cells) - before;
            if change < 0.0 {
                found.push(Fix {
                    source: *source,
                    target: *target,
                    score: float(target.size()) / (-change * distance(source.id, target.id)),
                });
            }
        }
    }
    found.sort_by(|a, b| b.score.total_cmp(&a.score));
    found
}

#[cfg(test)]
mod tests {
    use super::*;

    fn grid(rows: &[&[u32]]) -> Grid {
        Grid {
            rows: rows.len(),
            cols: rows[0].len(),
            ids: rows.iter().flat_map(|row| row.iter().copied()).collect(),
        }
    }

    #[test]
    fn a_column_with_one_odd_cell_is_three_regions() {
        let found = regions(&grid(&[&[1], &[1], &[2], &[1], &[1]]));
        let mut sizes: Vec<(u32, usize)> = found.iter().map(|r| (r.id, r.size())).collect();
        sizes.sort_unstable();
        assert_eq!(sizes, [(1, 2), (1, 2), (2, 1)]);
    }

    #[test]
    fn a_uniform_block_is_one_region() {
        let found = regions(&grid(&[&[3, 3], &[3, 3]]));
        assert_eq!(found.len(), 1);
        assert_eq!(found[0].size(), 4);
    }

    #[test]
    fn two_blocks_side_by_side_stay_two_regions() {
        let found = regions(&grid(&[&[1, 1, 2, 2], &[1, 1, 2, 2]]));
        assert_eq!(found.len(), 2);
    }

    #[test]
    fn the_odd_cell_is_proposed_to_take_the_fingerprint_of_its_neighbours() {
        let found = regions(&grid(&[
            &[1],
            &[1],
            &[1],
            &[1],
            &[2],
            &[1],
            &[1],
            &[1],
            &[1],
        ]));
        let proposed = fixes(&found, 9, &|_| true, &|_| false, &|_, _| 1.0);
        let best = proposed.first().expect("a fix");
        assert_eq!(best.source.id, 2);
        assert_eq!((best.source.top, best.source.bottom), (4, 4));
        assert_eq!(best.target.id, 1);
    }

    #[test]
    fn aggregates_and_non_formulas_are_not_sources_and_non_formulas_are_not_targets() {
        let found = regions(&grid(&[&[1], &[1], &[1], &[1], &[2]]));
        let proposed = fixes(&found, 5, &|_| true, &|id| id == 2, &|_, _| 1.0);
        assert!(proposed.iter().all(|fix| fix.source.id != 2));
        let proposed = fixes(&found, 5, &|id| id != 2, &|_| false, &|_, _| 1.0);
        assert_eq!(proposed.len(), 0);
    }
}
