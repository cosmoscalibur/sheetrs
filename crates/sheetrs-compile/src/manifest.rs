//! The manifest: which cells of a workbook are the inputs of the compiled one and which are its
//! outputs. The compiler writes the ones it detects and reads the ones a user narrows.

use std::collections::HashSet;

use serde::{Deserialize, Serialize};

use crate::{Error, Target};

/// The version of the manifest that this build writes and reads.
pub const VERSION: u32 = 2;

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

/// The clock of the system that `TODAY` and `NOW` read when no moment is given.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "lowercase")]
pub enum SystemClock {
    /// The time of the system where the calculation runs, in the time zone that system has. It is not available on
    /// WebAssembly, which has no time zone to read: a calculation that needs the moment there is an error.
    Local,
    /// The time of the system in UTC, which every platform has.
    #[default]
    Utc,
}

impl SystemClock {
    /// The clock of the calculation that this choice stands for.
    #[must_use]
    pub fn select_clock(self) -> sheetrs_calc::Clock {
        match self {
            Self::Local => sheetrs_calc::Clock::Local,
            Self::Utc => sheetrs_calc::Clock::Utc,
        }
    }
}

/// What a compiled workbook takes and gives.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(deny_unknown_fields)]
pub struct Manifest {
    /// The version of the format of the manifest.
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
    /// The clock of the system that the workbook reads when no moment is given, both when it is
    /// compiled and when the compiled form runs; UTC when it is not given. The compiled form
    /// keeps the choice.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub clock: Option<SystemClock>,
}

impl Manifest {
    /// The clock of the system that the manifest chooses.
    #[must_use]
    pub fn system_clock(&self) -> SystemClock {
        self.clock.unwrap_or_default()
    }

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
