//! The manifest: which cells of a workbook are the inputs of the compiled one and which are its
//! outputs. The compiler writes the ones it detects and reads the ones a user narrows.

use std::collections::HashSet;
use std::fmt;

use serde::de::value::MapAccessDeserializer;
use serde::de::{MapAccess, SeqAccess, Visitor};
use serde::ser::SerializeMap;
use serde::{Deserialize, Deserializer, Serialize, Serializer};

use sheetrs_core::{CellPos, Workbook, is_same_name};
use sheetrs_formula::ast::{Area, Kind};
use sheetrs_formula::{Context, Dialect, parse_name};

use crate::model::dialect_of;
use crate::{Error, Now, Target};

/// The version of the manifest that this build writes and reads.
pub const VERSION: u32 = 1;

/// Pairs of texts, written as a JSON object whose keys keep the order they were written in.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct Pairs(pub Vec<(String, String)>);

impl Pairs {
    fn is_empty(&self) -> bool {
        self.0.is_empty()
    }
}

impl Serialize for Pairs {
    fn serialize<S: Serializer>(&self, serializer: S) -> Result<S::Ok, S::Error> {
        let mut map = serializer.serialize_map(Some(self.0.len()))?;
        for (key, value) in &self.0 {
            map.serialize_entry(key, value)?;
        }
        map.end()
    }
}

impl<'de> Deserialize<'de> for Pairs {
    fn deserialize<D: Deserializer<'de>>(deserializer: D) -> Result<Self, D::Error> {
        struct PairsVisitor;
        impl<'de> Visitor<'de> for PairsVisitor {
            type Value = Pairs;

            fn expecting(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
                formatter.write_str("an object of texts")
            }

            fn visit_map<A: MapAccess<'de>>(self, mut map: A) -> Result<Pairs, A::Error> {
                let mut seen = HashSet::new();
                let mut pairs = Vec::new();
                while let Some((key, value)) = map.next_entry::<String, String>()? {
                    if !seen.insert(key.clone()) {
                        return Err(serde::de::Error::custom(format!(
                            "{key:?} is written twice"
                        )));
                    }
                    pairs.push((key, value));
                }
                Ok(Pairs(pairs))
            }
        }
        deserializer.deserialize_map(PairsVisitor)
    }
}

/// The names of the workbook that an entry lists: the names alone, as a person writes them, or each with the cell or the
/// range that it stands for once the workbook has resolved them (see [`Manifest::resolve`]), which is how a compiled form
/// states them.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum Names {
    /// The names as written, a list of texts.
    Declared(Vec<String>),
    /// The names with the cell or the range of their definition, an object from the name to its reference.
    Defined(Pairs),
}

impl Default for Names {
    fn default() -> Self {
        Self::Declared(Vec::new())
    }
}

impl Names {
    fn is_empty(&self) -> bool {
        match self {
            Self::Declared(names) => names.is_empty(),
            Self::Defined(pairs) => pairs.is_empty(),
        }
    }
}

impl Serialize for Names {
    fn serialize<S: Serializer>(&self, serializer: S) -> Result<S::Ok, S::Error> {
        match self {
            Self::Declared(names) => names.serialize(serializer),
            Self::Defined(pairs) => pairs.serialize(serializer),
        }
    }
}

impl<'de> Deserialize<'de> for Names {
    fn deserialize<D: Deserializer<'de>>(deserializer: D) -> Result<Self, D::Error> {
        struct NamesVisitor;
        impl<'de> Visitor<'de> for NamesVisitor {
            type Value = Names;

            fn expecting(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
                formatter.write_str("a list of names or an object from each name to its reference")
            }

            fn visit_seq<A: SeqAccess<'de>>(self, mut seq: A) -> Result<Names, A::Error> {
                let mut names = Vec::new();
                while let Some(name) = seq.next_element::<String>()? {
                    names.push(name);
                }
                Ok(Names::Declared(names))
            }

            fn visit_map<A: MapAccess<'de>>(self, map: A) -> Result<Names, A::Error> {
                let pairs = Pairs::deserialize(MapAccessDeserializer::new(map))?;
                Ok(if pairs.is_empty() {
                    Names::default()
                } else {
                    Names::Defined(pairs)
                })
            }
        }
        deserializer.deserialize_any(NamesVisitor)
    }
}

/// The cells and ranges that a compiled workbook takes values for, or gives the values of, by how they are named.
#[derive(Debug, Clone, Default, PartialEq, Eq, Serialize, Deserialize)]
#[serde(deny_unknown_fields)]
pub struct Entries {
    /// The names of the workbook; the data uses the name, and the workbook says the cell or the range.
    #[serde(default, skip_serializing_if = "Names::is_empty")]
    pub names: Names,
    /// Cells and ranges as `Sheet!A1` or `Sheet!A1:B2`; the data uses the reference.
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub refs: Vec<String>,
    /// The names that the data uses, each with its cell or range. An alias is not a name of the workbook.
    #[serde(default, skip_serializing_if = "Pairs::is_empty")]
    pub aliases: Pairs,
}

impl Entries {
    /// Whether there is no entry.
    #[must_use]
    pub fn is_empty(&self) -> bool {
        self.names.is_empty() && self.refs.is_empty() && self.aliases.is_empty()
    }

    /// The name that the data uses, when it has one, and the cell or the range of each entry: the names, then the
    /// references, then the aliases.
    ///
    /// # Errors
    ///
    /// [`Error::Manifest`] when a name has not been resolved (see [`Manifest::resolve`]) and [`Error::Reference`] for a
    /// reference that is not a cell or a range.
    pub fn places(&self) -> Result<Vec<(Option<&str>, Target)>, Error> {
        let mut places = Vec::new();
        match &self.names {
            Names::Declared(names) => {
                if let Some(name) = names.first() {
                    return Err(Error::Manifest(format!(
                        "{name:?} is a name of the workbook that has not been resolved"
                    )));
                }
            }
            Names::Defined(pairs) => {
                for (name, reference) in &pairs.0 {
                    places.push((Some(name.as_str()), Target::parse(reference)?));
                }
            }
        }
        for reference in &self.refs {
            places.push((None, Target::parse(reference)?));
        }
        for (name, reference) in &self.aliases.0 {
            places.push((Some(name.as_str()), Target::parse(reference)?));
        }
        Ok(places)
    }

    /// Checks the references and that no name or reference is used twice.
    fn check(&self) -> Result<(), Error> {
        let mut seen = HashSet::new();
        let mut keep = |key: String| {
            if seen.insert(key.clone()) {
                Ok(())
            } else {
                Err(Error::Duplicate(key))
            }
        };
        let listed: Vec<&str> = match &self.names {
            Names::Declared(names) => names.iter().map(String::as_str).collect(),
            Names::Defined(pairs) => pairs.0.iter().map(|(name, _)| name.as_str()).collect(),
        };
        // The names of a workbook are compared without regard to case, as the workbook finds them.
        for (index, name) in listed.iter().enumerate() {
            if listed[..index]
                .iter()
                .any(|before| is_same_name(before, name))
            {
                return Err(Error::Duplicate((*name).to_owned()));
            }
        }
        match &self.names {
            Names::Declared(names) => {
                for name in names {
                    keep(name.clone())?;
                }
            }
            Names::Defined(pairs) => {
                for (name, reference) in &pairs.0 {
                    keep(name.clone())?;
                    keep(Target::parse(reference)?.to_string())?;
                }
            }
        }
        for reference in &self.refs {
            keep(Target::parse(reference)?.to_string())?;
        }
        for (name, reference) in &self.aliases.0 {
            keep(name.clone())?;
            keep(Target::parse(reference)?.to_string())?;
        }
        Ok(())
    }

    /// The entries with the definition of each name of the workbook, which the workbook gives.
    fn resolve(&self, workbook: &Workbook) -> Result<Self, Error> {
        for (alias, _) in &self.aliases.0 {
            if workbook
                .names()
                .iter()
                .any(|defined| defined.scope.is_none() && is_same_name(&defined.name, alias))
            {
                return Err(Error::Manifest(format!(
                    "the alias {alias:?} is a name of the workbook: list it under names, or use another alias"
                )));
            }
        }
        let defined: Vec<(String, String)> = match &self.names {
            Names::Declared(names) => names
                .iter()
                .map(|name| Ok((name.clone(), defined_target(workbook, name)?.to_string())))
                .collect::<Result<_, Error>>()?,
            Names::Defined(pairs) => pairs
                .0
                .iter()
                .map(|(name, stated)| {
                    let found = defined_target(workbook, name)?;
                    let same = |left: &Target, right: &Target| {
                        Ok::<_, Error>(
                            left.sheet_index(workbook)? == right.sheet_index(workbook)?
                                && left.first == right.first
                                && left.last == right.last,
                        )
                    };
                    if !same(&found, &Target::parse(stated)?)? {
                        return Err(Error::Manifest(format!(
                            "the manifest says that the name {name:?} stands for {stated}, and the workbook defines it as {found}"
                        )));
                    }
                    Ok((name.clone(), found.to_string()))
                })
                .collect::<Result<_, Error>>()?,
        };
        let mut resolved = self.clone();
        resolved.names = if defined.is_empty() {
            Names::default()
        } else {
            Names::Defined(Pairs(defined))
        };
        Ok(resolved)
    }
}

/// What a compiled workbook takes and gives.
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(deny_unknown_fields)]
pub struct Manifest {
    /// The version of the format of the manifest; a file states it.
    pub version: u32,
    /// The inputs.
    #[serde(default, skip_serializing_if = "Entries::is_empty")]
    pub inputs: Entries,
    /// The outputs.
    #[serde(default, skip_serializing_if = "Entries::is_empty")]
    pub outputs: Entries,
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

impl Manifest {
    /// Reads the manifest from its JSON text.
    ///
    /// # Errors
    ///
    /// [`Error::Manifest`] when the text is not a manifest, [`Error::ManifestVersion`] for a
    /// version other than [`VERSION`], [`Error::Reference`] for a reference that is not a cell or a range
    /// and [`Error::Duplicate`] for two entries of one name.
    pub fn from_json(text: &[u8]) -> Result<Self, Error> {
        // The version is read first: a file of another version has fields this one refuses. The text is not parsed into
        // a generic value, which would sort the keys of an object and drop one that is written twice.
        #[derive(Deserialize)]
        struct Versioned {
            version: u64,
        }
        let versioned: Versioned =
            serde_json::from_slice(text).map_err(|error| Error::Manifest(error.to_string()))?;
        if versioned.version != u64::from(VERSION) {
            return Err(Error::ManifestVersion(
                u32::try_from(versioned.version).unwrap_or(u32::MAX),
            ));
        }
        let manifest: Self =
            serde_json::from_slice(text).map_err(|error| Error::Manifest(error.to_string()))?;
        manifest.check()?;
        Ok(manifest)
    }

    /// The manifest with the definition of each name of the workbook that it lists: the cell or the range that the defined
    /// name stands for, so that the manifest of a compiled form states them. A name of a sheet is not one of the workbook,
    /// and a name that stands for another name is not a cell or a range. A name that already states its definition must
    /// state the one that the workbook has.
    ///
    /// # Errors
    ///
    /// [`Error::Manifest`] when the workbook has no name of that name, the name is not a cell or a range of one sheet
    /// (a formula, a whole column or row, or the cells of several sheets), an alias is a name of the workbook, or a stated
    /// definition is not the one of the workbook.
    pub fn resolve(&self, workbook: &Workbook) -> Result<Self, Error> {
        let mut resolved = self.clone();
        resolved.inputs = self.inputs.resolve(workbook)?;
        resolved.outputs = self.outputs.resolve(workbook)?;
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
        self.inputs.check()?;
        self.outputs.check()?;
        Ok(())
    }
}

/// The name of the workbook that stands for exactly `target`, when it has one: a cell or a range that the workbook names
/// is written in the manifest by its name.
pub(crate) fn name_standing_for(workbook: &Workbook, target: &Target) -> Option<String> {
    let sheet = target.sheet_index(workbook).ok()?;
    workbook
        .names()
        .iter()
        .filter(|defined| defined.scope.is_none() && !defined.hidden)
        .find(|defined| {
            defined_target(workbook, &defined.name).is_ok_and(|found| {
                found
                    .sheet_index(workbook)
                    .is_ok_and(|index| index == sheet)
                    && found.first == target.first
                    && found.last == target.last
            })
        })
        .map(|defined| defined.name.clone())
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
