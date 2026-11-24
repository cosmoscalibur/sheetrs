//! The references that the operations on a selection act on.

use sheetrs_core::Workbook;

use crate::reference::{check_sheet, located};
use crate::{Error, Reference, Search, clear, find, values};

/// The references a plan has selected, in the order they were added, by `Select` or by the cells
/// that `Find` found. A selection is valid only for the operation that follows it, one that adds
/// to it or one that acts on it: any other operation between makes it stale, and a stale
/// selection refuses to be added to or acted on ([`Error::StaleSelection`]). It is never adjusted
/// to what the operations in between did.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct Selection {
    references: Vec<Reference>,
    stale: bool,
}

impl Selection {
    /// An empty selection.
    #[must_use]
    pub fn new() -> Self {
        Self::default()
    }

    /// The references, in the order they were added.
    #[must_use]
    pub fn references(&self) -> &[Reference] {
        &self.references
    }

    /// Adds `references` after the ones already selected.
    ///
    /// # Errors
    ///
    /// [`Error::StaleSelection`] when the selection is stale.
    pub fn extend(&mut self, references: impl IntoIterator<Item = Reference>) -> Result<(), Error> {
        self.check_fresh()?;
        self.references.extend(references);
        Ok(())
    }

    /// Adds `references`, which have to name sheets that are in `workbook`.
    pub(crate) fn select(
        &mut self,
        workbook: &Workbook,
        references: &[Reference],
    ) -> Result<(), Error> {
        for reference in references {
            check_sheet(workbook, reference)?;
        }
        self.extend(references.iter().cloned())
    }

    /// Adds one reference per cell that [`find`] finds.
    pub(crate) fn find(
        &mut self,
        workbook: &Workbook,
        target: &Reference,
        search: &Search,
        scope: Option<&[Reference]>,
    ) -> Result<(), Error> {
        self.check_fresh()?;
        let found = find(workbook, target, search, scope)?;
        self.extend(found.into_iter().map(Reference::from))
    }

    /// Empties every reference, after checking all of them, so that one that fails leaves the
    /// workbook as it was.
    pub(crate) fn clear(&self, workbook: &mut Workbook) -> Result<(), Error> {
        self.check_fresh()?;
        let prepared = self
            .references
            .iter()
            .map(|reference| clear::prepare(workbook, reference))
            .collect::<Result<Vec<_>, _>>()?;
        for one in prepared.into_iter().flatten() {
            clear::run(workbook, one)?;
        }
        Ok(())
    }

    /// Replaces the formulas of every reference by their values, after checking all of them.
    pub(crate) fn to_values(&self, workbook: &mut Workbook) -> Result<(), Error> {
        self.check_fresh()?;
        let mut prepared = Vec::new();
        for reference in &self.references {
            if let Some((sheet, first, last)) = located(workbook, reference)? {
                prepared.push(values::prepare(workbook, &sheet, first, last)?);
            }
        }
        for one in prepared {
            values::run(workbook, one, &mut sheetrs_calc::Session::new())?;
        }
        Ok(())
    }

    /// Whether an operation between the selection and the one that uses it left it stale: it no
    /// longer says what was selected.
    #[must_use]
    pub fn is_stale(&self) -> bool {
        self.stale
    }

    /// Fails with [`Error::StaleSelection`] when the selection went stale.
    fn check_fresh(&self) -> Result<(), Error> {
        if self.stale {
            Err(Error::StaleSelection)
        } else {
            Ok(())
        }
    }

    /// Makes a selection that holds references stale: the operation that ran is not one that
    /// adds to it or acts on it. The references stay as they were.
    pub(crate) fn invalidate(&mut self) {
        if !self.references.is_empty() {
            self.stale = true;
        }
    }
}
