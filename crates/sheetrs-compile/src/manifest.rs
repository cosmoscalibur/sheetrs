//! The manifest: which cells of a workbook are the inputs of the compiled one and which are its
//! outputs. The compiler writes the ones it detects and reads the ones a user narrows.

use std::collections::HashSet;

use serde::{Deserialize, Serialize};

use crate::{Error, Now, Target};

/// The version of the manifest that this build writes and reads.
pub const VERSION: u32 = 1;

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
