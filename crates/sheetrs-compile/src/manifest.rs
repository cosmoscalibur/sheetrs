//! The manifest: which cells of a workbook are the inputs of the compiled one and which are its
//! outputs. The compiler writes the ones it detects and reads the ones a user narrows.

use std::collections::HashSet;

use serde::{Deserialize, Serialize};

use sheetrs_core::{CellPos, Workbook, is_same_name};
use sheetrs_formula::ast::{Area, Kind};
use sheetrs_formula::{Context, Dialect, parse_name};

use crate::model::dialect_of;
use crate::{Error, Now, Target};

/// The version of the manifest that this build writes and reads.
pub const VERSION: u32 = 1;

/// A cell or a range that the compiled workbook takes values for.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(deny_unknown_fields)]
pub struct Input {
    /// The name that the input data uses; the reference when there is none. Without a reference it is the name of the
    /// workbook that says the cell or the range (see [`Manifest::resolve`]).
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub name: Option<String>,
    /// The cell or the range, as `Sheet!A1` or `Sheet!A1:B2`.
    #[serde(default, rename = "ref", skip_serializing_if = "Option::is_none")]
    pub reference: Option<String>,
}

/// A cell or a range that the compiled workbook gives the values of.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(deny_unknown_fields)]
pub struct Output {
    /// The name that the output data uses; the reference when there is none. Without a reference it is the name of the
    /// workbook that says the cell or the range (see [`Manifest::resolve`]).
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub name: Option<String>,
    /// The cell or the range, as `Sheet!A1` or `Sheet!A1:B2`.
    #[serde(default, rename = "ref", skip_serializing_if = "Option::is_none")]
    pub reference: Option<String>,
}

/// What a compiled workbook takes and gives.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(deny_unknown_fields)]
pub struct Manifest {
    /// The version of the format of the manifest; a file that does not state it is of the current one.
    #[serde(default = "current_version")]
    pub version: u32,
    /// The inputs.
    #[serde(default)]
    pub inputs: Vec<Input>,
    /// The outputs.
    #[serde(default)]
    pub outputs: Vec<Output>,
    /// The locale the workbook is calculated in when it is compiled (`es-CO`); `en_US` when it is
    /// not given. The compiled form keeps it.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub locale: Option<String>,
    /// The moment that `TODAY` and `NOW` give, both when the workbook is compiled and when the compiled form runs
    /// without a moment of its own; the local clock when it is not given. The compiled form keeps it as it is
    /// written: a clock is read in each call, and only a timestamp or a serial date fixes a moment.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub now: Option<Now>,
    /// The seed of `RAND`, `RANDBETWEEN` and `RANDARRAY`, both when the workbook is compiled and in every run of the
    /// compiled form; the generator of the system when it is not given.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub seed: Option<u64>,
    /// Whether every formula is calculated, as a forced calculation does, when the workbook is compiled, and not only
    /// what is pending in it. The compiled form does not keep it: a run calculates what its inputs change.
    #[serde(default, skip_serializing_if = "std::ops::Not::not")]
    pub all: bool,
}

/// The version that a manifest without one has.
const fn current_version() -> u32 {
    VERSION
}

impl Manifest {
    /// Reads the manifest from its JSON text.
    ///
    /// # Errors
    ///
    /// [`Error::Manifest`] when the text is not a manifest, [`Error::ManifestVersion`] for a
    /// version other than [`VERSION`], [`Error::Reference`] for a reference that is not a cell or a range
    /// and [`Error::Duplicate`] for two entries of one name.
    pub fn from_json(text: &[u8]) -> Result<Self, Error> {
        let value: serde_json::Value =
            serde_json::from_slice(text).map_err(|error| Error::Manifest(error.to_string()))?;
        // The version is read first: a file of another version has fields this one refuses.
        if let Some(version) = value.get("version").and_then(serde_json::Value::as_u64)
            && version != u64::from(VERSION)
        {
            return Err(Error::ManifestVersion(
                u32::try_from(version).unwrap_or(u32::MAX),
            ));
        }
        let manifest: Self =
            serde_json::from_value(value).map_err(|error| Error::Manifest(error.to_string()))?;
        manifest.check()?;
        Ok(manifest)
    }

    /// The manifest with the reference of each entry that has only a name: the cell or the range that the defined name
    /// `name` of the workbook stands for. A name of a sheet is not one of the workbook, a name that stands for another
    /// name is not a cell or a range, and an entry that has a reference keeps it and takes the name as the alias that the
    /// data uses.
    ///
    /// # Errors
    ///
    /// [`Error::Manifest`] when the workbook has no name of that name, or the name is not a cell or a range of one sheet
    /// (a formula, a whole column or row, or the cells of several sheets).
    pub fn resolve(&self, workbook: &Workbook) -> Result<Self, Error> {
        let mut resolved = self.clone();
        let entries = resolved
            .inputs
            .iter_mut()
            .map(|input| (&input.name, &mut input.reference))
            .chain(
                resolved
                    .outputs
                    .iter_mut()
                    .map(|output| (&output.name, &mut output.reference)),
            );
        for (name, reference) in entries {
            if let (None, Some(name)) = (&reference, name) {
                *reference = Some(defined_target(workbook, name)?.to_string());
            }
        }
        resolved.check()?;
        Ok(resolved)
    }

    /// The manifest as JSON text, indented so that a person edits it.
    ///
    /// # Errors
    ///
    /// [`Error::Manifest`] when the manifest cannot be serialized.
    pub fn to_json(&self) -> Result<String, Error> {
        serde_json::to_string_pretty(self)
            .map(|text| text + "\n")
            .map_err(|error| Error::Manifest(error.to_string()))
    }

    /// Checks the version, the references and that no name is used twice among the inputs or
    /// among the outputs.
    ///
    /// # Errors
    ///
    /// As [`Manifest::from_json`].
    pub fn check(&self) -> Result<(), Error> {
        if self.version != VERSION {
            return Err(Error::ManifestVersion(self.version));
        }
        if let Some(tag) = &self.locale {
            sheetrs_core::Locale::from_tag(tag)
                .map_err(|error| Error::Manifest(error.to_string()))?;
        }
        let mut seen = HashSet::new();
        for input in &self.inputs {
            for key in entry_keys(input.name.as_deref(), input.reference.as_deref())? {
                if !seen.insert(key.clone()) {
                    return Err(Error::Duplicate(key));
                }
            }
        }
        let mut seen = HashSet::new();
        for output in &self.outputs {
            for key in entry_keys(output.name.as_deref(), output.reference.as_deref())? {
                if !seen.insert(key.clone()) {
                    return Err(Error::Duplicate(key));
                }
            }
        }
        Ok(())
    }
}

/// The texts that answer to an entry: its name, when it has one, and its reference in the form that [`Target`] prints,
/// when it has one.
///
/// # Errors
///
/// [`Error::Manifest`] for an entry with neither, and [`Error::Reference`] for a reference that is not a cell or a range.
fn entry_keys(name: Option<&str>, reference: Option<&str>) -> Result<Vec<String>, Error> {
    let mut keys = Vec::new();
    match reference {
        Some(text) => keys.push(Target::parse(text)?.to_string()),
        None if name.is_none() => {
            return Err(Error::Manifest(
                "an input or an output needs a name or a reference".to_owned(),
            ));
        }
        None => {}
    }
    keys.extend(name.map(str::to_owned));
    Ok(keys)
}

/// The place of an entry once its name is resolved.
///
/// # Errors
///
/// [`Error::Manifest`] for an entry that is not resolved and [`Error::Reference`] for a reference that is not a cell or
/// a range.
fn place_of(name: Option<&str>, reference: Option<&str>) -> Result<Target, Error> {
    match reference {
        Some(text) => Target::parse(text),
        None => Err(Error::Manifest(format!(
            "{} has no reference and the workbook has not resolved its name",
            name.unwrap_or("an entry")
        ))),
    }
}

impl Input {
    /// The cell or the range of the input.
    ///
    /// # Errors
    ///
    /// As [`Manifest::check`], and [`Error::Manifest`] when the input has only a name that is not resolved.
    pub fn target(&self) -> Result<Target, Error> {
        place_of(self.name.as_deref(), self.reference.as_deref())
    }
}

impl Output {
    /// The cell or the range of the output.
    ///
    /// # Errors
    ///
    /// As [`Input::target`].
    pub fn target(&self) -> Result<Target, Error> {
        place_of(self.name.as_deref(), self.reference.as_deref())
    }
}

/// The cell or the range that the name of the workbook `name` stands for.
fn defined_target(workbook: &Workbook, name: &str) -> Result<Target, Error> {
    let defined = workbook
        .names()
        .iter()
        .find(|defined| defined.scope.is_none() && is_same_name(&defined.name, name))
        .ok_or_else(|| Error::Manifest(format!("{name:?} is not a name of the workbook")))?;
    let not_a_place = || {
        Error::Manifest(format!(
            "the name {name:?} of the workbook is not a cell or a range of a sheet"
        ))
    };
    let dialect = dialect_of(workbook);
    let names: Vec<&str> = workbook.names().iter().map(|n| n.name.as_str()).collect();
    let sheets: Vec<&str> = workbook.sheets().map(|view| view.name()).collect();
    let context = Context {
        names: &names,
        sheets: Some(&sheets),
    };
    let body = match dialect {
        Dialect::Ooxml => defined.expression.as_str(),
        Dialect::OpenFormula => defined
            .expression
            .strip_prefix("of:=")
            .unwrap_or(&defined.expression),
    };
    let expression = parse_name(body, dialect, context).map_err(|_| not_a_place())?;
    let Kind::Reference(reference) = &expression.kind else {
        return Err(not_a_place());
    };
    let sheet = match &reference.sheets {
        Some(sheets) if sheets.last.is_none() => sheets.first.as_str(),
        _ => return Err(not_a_place()),
    };
    let corner = |cell: &sheetrs_formula::ast::Cell| CellPos {
        row: cell.row.index,
        col: cell.col.index,
    };
    let (first, last) = match reference.area {
        Area::Cell(cell) => (corner(&cell), corner(&cell)),
        Area::Range(first, last) => (corner(&first), corner(&last)),
        Area::Columns(..) | Area::Rows(..) => return Err(not_a_place()),
    };
    let target = Target::of(
        sheet,
        CellPos {
            row: first.row.min(last.row),
            col: first.col.min(last.col),
        },
        CellPos {
            row: first.row.max(last.row),
            col: first.col.max(last.col),
        },
    );
    target.sheet_index(workbook).map_err(|_| {
        Error::Manifest(format!(
            "the name {name:?} of the workbook stands for a sheet that the workbook does not have"
        ))
    })?;
    Ok(target)
}
