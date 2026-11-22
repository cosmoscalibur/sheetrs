//! The manifest: which cells of a workbook are the inputs of the compiled one and which are its
//! outputs. The compiler writes the ones it detects and reads the ones a user narrows.

use std::collections::HashSet;

use serde::{Deserialize, Serialize};

use crate::{Error, Target};

/// The version of the manifest that this build writes and reads.
pub const VERSION: u32 = 1;

/// The type of what an input holds.
#[derive(Debug, Clone, Copy, PartialEq, Eq, PartialOrd, Ord, Default, Serialize, Deserialize)]
#[serde(rename_all = "snake_case")]
pub enum Kind {
    /// A number.
    Number,
    /// Text.
    Text,
    /// A boolean.
    Bool,
    /// Any value.
    #[default]
    Any,
}

/// A cell or a range that the compiled workbook takes values for.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(deny_unknown_fields)]
pub struct Input {
    /// The name that the input data uses; the reference when there is none.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub name: Option<String>,
    /// The cell or the range, as `Sheet!A1` or `Sheet!A1:B2`.
    #[serde(rename = "ref")]
    pub reference: String,
    /// What the cells hold.
    #[serde(default, rename = "type")]
    pub kind: Kind,
}

/// A cell or a range that the compiled workbook gives the values of.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(deny_unknown_fields)]
pub struct Output {
    /// The name that the output data uses; the reference when there is none.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub name: Option<String>,
    /// The cell or the range, as `Sheet!A1` or `Sheet!A1:B2`.
    #[serde(rename = "ref")]
    pub reference: String,
}

/// What a compiled workbook takes and gives.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(deny_unknown_fields)]
pub struct Manifest {
    /// The version of the format of the manifest.
    pub version: u32,
    /// Whether the compiled workbook drops what no output depends on: the cells that are neither
    /// inputs, outputs nor read, directly or through other formulas, by an output.
    #[serde(default = "yes")]
    pub prune: bool,
    /// The sheets of the compiled workbook, in order. A sheet is never dropped, only emptied, so
    /// that the position of each one, which `SHEET` and the references across sheets read, stays.
    #[serde(default)]
    pub sheets: Vec<String>,
    /// The inputs.
    #[serde(default)]
    pub inputs: Vec<Input>,
    /// The outputs.
    #[serde(default)]
    pub outputs: Vec<Output>,
}

fn yes() -> bool {
    true
}

impl Manifest {
    /// Reads the manifest from its JSON text.
    ///
    /// # Errors
    ///
    /// [`Error::Manifest`] when the text is not a manifest, [`Error::ManifestVersion`] for a
    /// version other than 1, [`Error::Reference`] for a reference that is not a cell or a range
    /// and [`Error::Duplicate`] for two entries of one name.
    pub fn from_json(text: &[u8]) -> Result<Self, Error> {
        let manifest: Self =
            serde_json::from_slice(text).map_err(|error| Error::Manifest(error.to_string()))?;
        manifest.check()?;
        Ok(manifest)
    }

    /// The manifest as JSON text, indented so that a person edits it.
    ///
    #[must_use]
    pub fn to_json(&self) -> String {
        serde_json::to_string_pretty(self).unwrap_or_default() + "\n"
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
        let mut seen = HashSet::new();
        for input in &self.inputs {
            let target = Target::parse(&input.reference)?;
            for key in input_keys(input.name.as_deref(), &target) {
                if !seen.insert(key.clone()) {
                    return Err(Error::Duplicate(key));
                }
            }
        }
        let mut seen = HashSet::new();
        for output in &self.outputs {
            let target = Target::parse(&output.reference)?;
            for key in input_keys(output.name.as_deref(), &target) {
                if !seen.insert(key.clone()) {
                    return Err(Error::Duplicate(key));
                }
            }
        }
        Ok(())
    }
}

/// The texts that answer to an entry: its name, when it has one, and its reference in the form
/// that [`Target`] prints.
pub(crate) fn input_keys(name: Option<&str>, target: &Target) -> Vec<String> {
    let mut keys = vec![target.to_string()];
    if let Some(name) = name {
        keys.push(name.to_owned());
    }
    keys
}
