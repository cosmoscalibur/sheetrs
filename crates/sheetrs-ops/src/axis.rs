//! The lines of one axis of a sheet as a plan has changed them: which line of the workbook as it
//! was read each place holds, so that coordinates written against the workbook as it was read
//! (the original frame) and coordinates written against the workbook as the earlier operations
//! left it (the sequential frame) can be told into each other.

/// A run of consecutive lines: either lines of the workbook as it was read, from `origin`, or
/// lines that were inserted.
#[derive(Debug, Clone, Copy)]
struct Segment {
    origin: Option<u64>,
    len: u64,
}

/// More lines than any sheet has, which stands for all the lines past the ones edited.
const OPEN: u64 = u64::MAX / 4;

/// A run of lines, as its first line and how many follow.
pub(crate) type Run = (u64, u64);

/// The lines of one axis of a sheet.
#[derive(Debug, Clone)]
pub(crate) struct AxisMap {
    segments: Vec<Segment>,
}

impl AxisMap {
    /// The axis of a sheet no operation has changed.
    pub(crate) fn new() -> Self {
        Self {
            segments: vec![Segment {
                origin: Some(0),
                len: OPEN,
            }],
        }
    }

    /// Makes a segment start at the place `at` and returns its index.
    fn split(&mut self, at: u64) -> usize {
        let mut start = 0;
        for index in 0..self.segments.len() {
            let segment = self.segments[index];
            if at == start {
                return index;
            }
            if at < start + segment.len {
                let head = at - start;
                self.segments[index].len = head;
                self.segments.insert(
                    index + 1,
                    Segment {
                        origin: segment.origin.map(|origin| origin + head),
                        len: segment.len - head,
                    },
                );
                return index + 1;
            }
            start += segment.len;
        }
        self.segments.len()
    }

    /// Deletes the lines of `run`; returns the lines of the workbook as it was read that were
    /// deleted, in order.
    pub(crate) fn delete(&mut self, (first, count): Run) -> Vec<Run> {
        let from = self.split(first);
        let to = self.split(first + count);
        let removed: Vec<Segment> = self.segments.drain(from..to).collect();
        removed
            .into_iter()
            .filter_map(|segment| segment.origin.map(|origin| (origin, segment.len)))
            .collect()
    }

    /// Inserts `count` new lines before the place `first`.
    pub(crate) fn insert(&mut self, first: u64, count: u64) {
        let at = self.split(first);
        self.segments.insert(
            at,
            Segment {
                origin: None,
                len: count,
            },
        );
    }

    /// The lines of the workbook as it was read that the places of `run` hold, in order and with
    /// consecutive lines joined; `None` when one of them holds an inserted line.
    pub(crate) fn originals(&self, (first, count): Run) -> Option<Vec<Run>> {
        let end = first + count;
        let mut found: Vec<Run> = Vec::new();
        let mut start = 0;
        for segment in &self.segments {
            let stop = start + segment.len;
            let (low, high) = (start.max(first), stop.min(end));
            if low < high {
                let origin = segment.origin?;
                join(&mut found, (origin + (low - start), high - low));
            }
            start = stop;
            if start >= end {
                break;
            }
        }
        Some(found)
    }

    /// The places that the lines of `run`, in the workbook as it was read, hold now, in order and
    /// with consecutive places joined; the lines that were deleted have none.
    pub(crate) fn currents(&self, (first, count): Run) -> Vec<Run> {
        let end = first + count;
        let mut found: Vec<Run> = Vec::new();
        let mut start = 0;
        for segment in &self.segments {
            if let Some(origin) = segment.origin {
                let stop = origin + segment.len;
                let (low, high) = (origin.max(first), stop.min(end));
                if low < high {
                    join(&mut found, (start + (low - origin), high - low));
                }
            }
            start += segment.len;
        }
        found
    }

    /// The place where lines inserted before the line `first` of the workbook as it was read go:
    /// where that line is, or where the next one that was not deleted is.
    pub(crate) fn insertion_point(&self, first: u64) -> u64 {
        let mut start = 0;
        for segment in &self.segments {
            if let Some(origin) = segment.origin
                && origin + segment.len > first
            {
                return start + first.saturating_sub(origin);
            }
            start += segment.len;
        }
        start
    }
}

/// Adds `run` after the last of `runs`, joined to it when they touch.
fn join(runs: &mut Vec<Run>, run: Run) {
    match runs.last_mut() {
        Some((first, count)) if *first + *count == run.0 => *count += run.1,
        _ => runs.push(run),
    }
}

/// `runs` in order, overlapping or touching runs joined into one.
pub(crate) fn merged(mut runs: Vec<Run>) -> Vec<Run> {
    runs.sort_unstable();
    let mut joined: Vec<Run> = Vec::new();
    for (first, count) in runs {
        match joined.last_mut() {
            Some((low, len)) if first <= *low + *len => {
                *len = (*len).max(first + count - *low);
            }
            _ => joined.push((first, count)),
        }
    }
    joined
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn deleting_twice_removes_originals() {
        let mut map = AxisMap::new();
        assert_eq!(map.delete((2, 1)), vec![(2, 1)]);
        assert_eq!(map.delete((2, 1)), vec![(3, 1)]);
        assert_eq!(map.originals((0, 4)), Some(vec![(0, 2), (4, 2)]));
        assert_eq!(map.currents((1, 4)), vec![(1, 2)]);
    }

    #[test]
    fn inserted_lines_have_no_original() {
        let mut map = AxisMap::new();
        map.insert(1, 2);
        assert_eq!(map.originals((0, 2)), None);
        assert_eq!(map.originals((3, 2)), Some(vec![(1, 2)]));
        assert_eq!(map.insertion_point(1), 3);
    }

    #[test]
    fn runs_join_when_they_touch() {
        assert_eq!(merged(vec![(5, 1), (2, 2), (4, 1)]), vec![(2, 4)]);
        assert_eq!(merged(vec![(2, 4), (3, 1)]), vec![(2, 4)]);
    }
}
