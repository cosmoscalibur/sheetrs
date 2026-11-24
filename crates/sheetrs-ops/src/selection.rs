//! A selection: the references that an action is done to, built and acted on in one step.

use sheetrs_core::Workbook;

use crate::reference::{check_sheet, located};
use crate::{Error, Reference, Search, clear, find, values};

/// Where some of the references of a selection come from.
#[derive(Debug, Clone, PartialEq)]
pub enum Source {
    /// References the caller names, which have to name sheets that are in the workbook.
    References(Vec<Reference>),
    /// The cells that [`find`] finds, one reference per cell.
    Find {
        /// Where to look when there is no `scope`.
        target: Reference,
        /// The text and how to match it.
        search: Search,
        /// The references to look in, in the order they are visited.
        scope: Option<Vec<Reference>>,
    },
}

/// What is done to every reference of a selection.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum SelectedAction {
    /// Empties what [`crate::Operation::Clear`] empties.
    Clear,
    /// Replaces the formulas by the values they cache.
    ToValues,
}

/// Builds the references of `sources`, in order, without changing the workbook.
fn build(workbook: &Workbook, sources: &[Source]) -> Result<Vec<Reference>, Error> {
    let mut references = Vec::new();
    for source in sources {
        match source {
            Source::References(named) => {
                for reference in named {
                    check_sheet(workbook, reference)?;
                }
                references.extend(named.iter().cloned());
            }
            Source::Find {
                target,
                search,
                scope,
            } => {
                let found = find(workbook, target, search, scope.as_deref())?;
                references.extend(found.into_iter().map(Reference::from));
            }
        }
    }
    Ok(references)
}

/// Does `action` to the references of `sources`, after checking all of them, so that one that
/// fails leaves the workbook as it was. Gives whether a formula became a value.
pub(crate) fn act(
    workbook: &mut Workbook,
    sources: &[Source],
    action: SelectedAction,
) -> Result<bool, Error> {
    let references = build(workbook, sources)?;
    match action {
        SelectedAction::Clear => {
            let prepared = references
                .iter()
                .map(|reference| clear::prepare(workbook, reference))
                .collect::<Result<Vec<_>, _>>()?;
            for one in prepared.into_iter().flatten() {
                clear::run(workbook, one)?;
            }
            Ok(false)
        }
        SelectedAction::ToValues => {
            let mut prepared = Vec::new();
            for reference in &references {
                if let Some((sheet, first, last)) = located(workbook, reference)? {
                    prepared.push(values::prepare(workbook, &sheet, first, last)?);
                }
            }
            let mut converted = false;
            for one in prepared {
                converted |= values::run(workbook, one, &mut sheetrs_calc::Session::new())?;
            }
            Ok(converted)
        }
    }
}
