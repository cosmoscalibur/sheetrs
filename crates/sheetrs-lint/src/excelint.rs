//! The analysis of `ExceLint` (Barowy, Berger and Zorn, OOPSLA 2018) over a grid of fingerprints: the sheet is cut
//! into rectangles of one fingerprint by the cuts that lower the normalised Shannon entropy most, adjacent
//! rectangles of one fingerprint are merged, and the rectangles that would lower the entropy of the sheet by
//! taking the fingerprint of a neighbour are proposed as fixes, best first.

use std::collections::HashMap;
use std::hash::{BuildHasherDefault, Hasher};

/// A hasher for the small whole numbers that are fingerprint ids: one multiplication, with none of the cost of the
/// default hasher, which protects against attackers that a table of ids built here does not have.
#[derive(Default)]
struct IdHasher(u64);

impl Hasher for IdHasher {
    fn finish(&self) -> u64 {
        self.0
    }

    fn write(&mut self, bytes: &[u8]) {
        for byte in bytes {
            self.0 = (self.0 ^ u64::from(*byte)).wrapping_mul(0x0100_0000_01b3);
        }
    }

    fn write_u32(&mut self, value: u32) {
        self.0 = u64::from(value).wrapping_mul(0x9e37_79b9_7f4a_7c15);
    }
}

type IdMap<V> = HashMap<u32, V, BuildHasherDefault<IdHasher>>;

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

/// `count` times its natural logarithm, which is zero for none.
fn weight(count: usize) -> f64 {
    if count == 0 {
        0.0
    } else {
        float(count) * libm::log(float(count))
    }
}

/// The entropy of a distribution over `total` cells whose counts have `weights` as the sum of `weight`, divided by
/// the entropy of `total` different cells so that it is between 0 and 1; one cell, or none, has none.
fn entropy(weights: f64, total: usize) -> f64 {
    if total <= 1 {
        return 0.0;
    }
    (weight(total) - weights) / weight(total)
}

/// The most cuts that the entropy chooses on a path before the region is halved.
const MOST_DEPTH: usize = 16;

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
        0,
        &mut found,
    );
    merge(found)
}

/// Splits `area` where the sum of the entropies of the two halves is least, until each half has one fingerprint.
fn cut(grid: &Grid, area: Region, depth: usize, found: &mut Vec<Region>) {
    let first_id = grid.at(area.top, area.left);
    let mixed = (area.top..=area.bottom)
        .any(|row| (area.left..=area.right).any(|col| grid.at(row, col) != first_id));
    if !mixed {
        found.push(Region {
            id: first_id,
            ..area
        });
        return;
    }
    // The entropy of a half of one cell is zero, so a region of many different fingerprints is peeled one line at
    // a time, which costs the square of its lines. Past `MOST_DEPTH` cuts the region is halved instead.
    let chosen = if depth >= MOST_DEPTH {
        let by_rows = area.bottom - area.top >= area.right - area.left;
        (
            by_rows,
            if by_rows {
                usize::midpoint(area.top, area.bottom)
            } else {
                usize::midpoint(area.left, area.right)
            },
        )
    } else {
        best_cut(grid, area)
    };
    let (first, second) = match chosen {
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
    cut(grid, first, depth + 1, found);
    cut(grid, second, depth + 1, found);
}

/// The cut of `area` with the least entropy in both halves: whether it is between rows, and the last line of the
/// first half. The counts of each half are updated one line at a time, so a cut costs the cells of its line.
fn best_cut(grid: &Grid, area: Region) -> (bool, usize) {
    let mut all: IdMap<usize> = IdMap::default();
    for row in area.top..=area.bottom {
        for col in area.left..=area.right {
            *all.entry(grid.at(row, col)).or_default() += 1;
        }
    }
    let cells = (area.bottom - area.top + 1) * (area.right - area.left + 1);
    let all_weights: f64 = all.values().map(|count| weight(*count)).sum();
    let mut best = (f64::INFINITY, true, area.top);
    for by_rows in [true, false] {
        let (from, to, cross) = if by_rows {
            (area.top, area.bottom, area.right - area.left + 1)
        } else {
            (area.left, area.right, area.bottom - area.top + 1)
        };
        let mut before: IdMap<usize> = IdMap::default();
        let (mut before_weights, mut after_weights) = (0.0, all_weights);
        let mut cells_before = 0;
        for line in from..to {
            for other in 0..cross {
                let id = if by_rows {
                    grid.at(line, area.left + other)
                } else {
                    grid.at(area.top + other, line)
                };
                let (in_before, in_all) = (before.entry(id).or_default(), all[&id]);
                let after = in_all - *in_before;
                before_weights += weight(*in_before + 1) - weight(*in_before);
                after_weights += weight(after - 1) - weight(after);
                *in_before += 1;
            }
            cells_before += cross;
            let score = entropy(before_weights, cells_before)
                + entropy(after_weights, cells - cells_before);
            if score < best.0 {
                best = (score, by_rows, line);
            }
        }
    }
    (best.1, best.2)
}

/// Merges rectangles of one fingerprint that touch along a whole side, until none do. Each pass sorts the regions
/// so that the ones that can merge are next to each other: stacked ones by column, side by side ones by row.
fn merge(mut regions: Vec<Region>) -> Vec<Region> {
    loop {
        let before = regions.len();
        for stacked in [true, false] {
            regions.sort_by_key(|region| {
                if stacked {
                    (
                        region.id,
                        region.left,
                        region.right,
                        region.top,
                        region.bottom,
                    )
                } else {
                    (
                        region.id,
                        region.top,
                        region.bottom,
                        region.left,
                        region.right,
                    )
                }
            });
            let mut folded: Vec<Region> = Vec::with_capacity(regions.len());
            for region in regions {
                match folded.last_mut().and_then(|last| join(last, &region)) {
                    Some(union) => *folded.last_mut().expect("a last region") = union,
                    None => folded.push(region),
                }
            }
            regions = folded;
        }
        if regions.len() == before {
            regions.sort_by_key(|region| (region.top, region.left, region.id));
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

/// The fixes of `regions` over `grid`, best first. Only regions of formulas (`is_formula`) are sources and targets,
/// and a source whose formulas are aggregates (`is_aggregate`) is left as it is, because an aggregate is expected
/// to differ from its neighbours. The target is a region that shares a whole side with the source. The distance
/// between two fingerprints is `distance`, which is at least 1.
pub(crate) fn fixes(
    grid: &Grid,
    regions: &[Region],
    is_formula: &dyn Fn(u32) -> bool,
    is_aggregate: &dyn Fn(u32) -> bool,
    distance: &dyn Fn(u32, u32) -> f64,
) -> Vec<Fix> {
    let cells = grid.rows * grid.cols;
    let mut owner = vec![0_usize; cells];
    for (index, region) in regions.iter().enumerate() {
        for row in region.top..=region.bottom {
            for col in region.left..=region.right {
                owner[row * grid.cols + col] = index;
            }
        }
    }
    let mut counts: IdMap<usize> = IdMap::default();
    for region in regions {
        *counts.entry(region.id).or_default() += region.size();
    }
    let weights: f64 = counts.values().map(|count| weight(*count)).sum();
    let before = entropy(weights, cells);
    let mut found = Vec::new();
    for source in regions
        .iter()
        .filter(|region| is_formula(region.id) && !is_aggregate(region.id))
    {
        let mut targets: Vec<usize> = Vec::new();
        let sides = [
            (source.top > 0).then(|| (source.top - 1, true)),
            (source.bottom + 1 < grid.rows).then(|| (source.bottom + 1, true)),
            (source.left > 0).then(|| (source.left - 1, false)),
            (source.right + 1 < grid.cols).then(|| (source.right + 1, false)),
        ];
        for (line, is_row) in sides.into_iter().flatten() {
            let along = if is_row {
                source.left..=source.right
            } else {
                source.top..=source.bottom
            };
            for other in along {
                let at = if is_row {
                    line * grid.cols + other
                } else {
                    other * grid.cols + line
                };
                if !targets.contains(&owner[at]) {
                    targets.push(owner[at]);
                }
            }
        }
        let moved = source.size();
        let in_source = counts[&source.id];
        for index in targets {
            let target = &regions[index];
            // A fix moves a region to a neighbour at least as large: the paper looks for what disrupts a
            // rectangle, and a larger region taking the fingerprint of a smaller one is not that.
            if target.id == source.id
                || target.size() < source.size()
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
            let in_target = counts[&target.id];
            let after_weights = weights - weight(in_source) - weight(in_target)
                + weight(in_source - moved)
                + weight(in_target + moved);
            let change = entropy(after_weights, cells) - before;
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
    }

    #[test]
    fn a_uniform_block_is_one_region_of_all_its_cells() {
        let found = regions(&grid(&[&[3, 3], &[3, 3]]));
        assert_eq!(found[0].size(), 4);
    }

    #[test]
    fn two_blocks_side_by_side_stay_two_regions() {
        let found = regions(&grid(&[&[1, 1, 2, 2], &[1, 1, 2, 2]]));
        assert_eq!(found.len(), 2);
    }

    #[test]
    fn the_odd_cell_is_proposed_as_the_source_of_a_fix() {
        let odd = grid(&[&[1], &[1], &[1], &[1], &[2], &[1], &[1], &[1], &[1]]);
        let found = regions(&odd);
        let proposed = fixes(&odd, &found, &|_| true, &|_| false, &|_, _| 1.0);
        let best = proposed.first().expect("a fix");
        assert_eq!(best.source.id, 2);
        assert_eq!((best.source.top, best.source.bottom), (4, 4));
    }

    #[test]
    fn the_fingerprint_that_the_odd_cell_is_proposed_to_take_is_the_one_of_its_neighbours() {
        let odd = grid(&[&[1], &[1], &[1], &[1], &[2], &[1], &[1], &[1], &[1]]);
        let found = regions(&odd);
        let proposed = fixes(&odd, &found, &|_| true, &|_| false, &|_, _| 1.0);
        assert_eq!(proposed.first().expect("a fix").target.id, 1);
    }

    #[test]
    fn aggregates_are_not_sources() {
        let column = grid(&[&[1], &[1], &[1], &[1], &[2]]);
        let found = regions(&column);
        let proposed = fixes(&column, &found, &|_| true, &|id| id == 2, &|_, _| 1.0);
        assert!(proposed.iter().all(|fix| fix.source.id != 2));
    }

    #[test]
    fn non_formulas_are_not_targets() {
        let column = grid(&[&[1], &[1], &[1], &[1], &[2]]);
        let found = regions(&column);
        let proposed = fixes(&column, &found, &|id| id != 2, &|_| false, &|_, _| 1.0);
        assert_eq!(proposed.len(), 0);
    }

    /// The regions of a column as (top, bottom, fingerprint), in order from the top.
    fn spans(ids: Vec<u32>) -> Vec<(usize, usize, u32)> {
        let mut found: Vec<(usize, usize, u32)> = regions(&Grid {
            rows: ids.len(),
            cols: 1,
            ids,
        })
        .iter()
        .map(|region| (region.top, region.bottom, region.id))
        .collect();
        found.sort_unstable();
        found
    }

    #[test]
    fn a_tall_column_of_runs_is_one_region_per_run() {
        let expected: Vec<(usize, usize, u32)> = (0..2000_u32)
            .map(|run| {
                let top = usize::try_from(run).expect("small") * 3;
                (top, top + 2, run)
            })
            .collect();
        assert_eq!(spans((0..6000).map(|row| row / 3).collect()), expected);
    }

    #[test]
    fn alternating_fingerprints_are_one_region_per_row() {
        let expected: Vec<(usize, usize, u32)> = (0..20_000_u32)
            .map(|row| {
                let at = usize::try_from(row).expect("small");
                (at, at, row % 2)
            })
            .collect();
        assert_eq!(spans((0..20_000).map(|row| row % 2).collect()), expected);
    }
}
