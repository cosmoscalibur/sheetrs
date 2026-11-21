//! The attributes that a row or a column has apart from its cells.

use std::collections::HashMap;
use std::hash::{Hash, Hasher};

/// The points that one unit of the width of an XLSX column stands for in `LibreOffice` 26.8 when
/// the default font is Calibri 11, the one that the XLSX writer gives the package it builds.
const POINTS_PER_CHARACTER: f64 = 5.5;

/// The height of a row or the width of a column, in the unit of the format it was read from.
/// A negative zero is the same size as zero, and a size that is not a number is the same as
/// itself, so that sizes can be compared and hashed.
#[derive(Debug, Clone, Copy)]
pub enum Size {
    /// Points, as an XLSX row height and every size of ODS once converted.
    Points(f64),
    /// Digits of the default font, as an XLSX column width.
    Characters(f64),
}

impl Size {
    /// The size in points.
    #[must_use]
    pub fn in_points(self) -> f64 {
        match self {
            Self::Points(points) => points + 0.0,
            Self::Characters(characters) => characters * POINTS_PER_CHARACTER,
        }
    }

    /// The size in digits of the default font.
    #[must_use]
    pub fn in_characters(self) -> f64 {
        match self {
            Self::Points(points) => points / POINTS_PER_CHARACTER,
            Self::Characters(characters) => characters + 0.0,
        }
    }

    /// The unit and the bits of the number, with `-0.0` as `0.0`.
    fn bits(self) -> (bool, u64) {
        match self {
            Self::Points(value) => (false, (value + 0.0).to_bits()),
            Self::Characters(value) => (true, (value + 0.0).to_bits()),
        }
    }
}

impl PartialEq for Size {
    fn eq(&self, other: &Self) -> bool {
        self.bits() == other.bits()
    }
}

impl Eq for Size {}

impl Hash for Size {
    fn hash<H: Hasher>(&self, state: &mut H) {
        self.bits().hash(state);
    }
}

/// What a row or a column has apart from its cells.
#[derive(Debug, Clone, Default, PartialEq, Eq, Hash)]
pub struct LineAttrs {
    /// Whether the line is hidden.
    pub hidden: bool,
    /// The height of a row or the width of a column, when it has one of its own.
    pub size: Option<Size>,
    /// Whether the size was set, as opposed to fitted to the contents by the program.
    pub custom: bool,
    /// The attributes of an XLSX package that the model does not interpret, as the package
    /// writes them; an ODS package has none.
    pub extra: String,
}

impl LineAttrs {
    /// Whether the line has nothing that sets it apart from one that has no attributes.
    #[must_use]
    pub fn is_default(&self) -> bool {
        !self.hidden && self.size.is_none() && self.extra.is_empty()
    }
}

/// The distinct attributes of the rows and columns of a sheet, each with the number that the
/// runs of lines refer to it by.
#[derive(Debug, Clone, Default)]
pub(crate) struct LineTable {
    items: Vec<LineAttrs>,
    ids: HashMap<LineAttrs, u32>,
}

impl LineTable {
    pub(crate) fn id(&mut self, attrs: &LineAttrs) -> u32 {
        if let Some(id) = self.ids.get(attrs) {
            return *id;
        }
        let id = u32::try_from(self.items.len()).unwrap_or(u32::MAX);
        self.ids.insert(attrs.clone(), id);
        self.items.push(attrs.clone());
        id
    }

    pub(crate) fn get(&self, id: u32) -> &LineAttrs {
        &self.items[id as usize]
    }

    #[cfg(test)]
    pub(crate) fn len(&self) -> usize {
        self.items.len()
    }
}

#[cfg(test)]
mod tests {
    use std::hash::{BuildHasher, BuildHasherDefault};

    use super::*;

    fn hashed(size: Size) -> u64 {
        BuildHasherDefault::<rustc_hash::FxHasher>::default().hash_one(size)
    }

    #[test]
    fn sizes_that_are_equal_hash_alike() {
        assert_eq!(Size::Points(-0.0), Size::Points(0.0));
        assert_eq!(hashed(Size::Points(-0.0)), hashed(Size::Points(0.0)));
        assert_ne!(Size::Points(0.0), Size::Characters(0.0));
        assert_eq!(Size::Points(f64::NAN), Size::Points(f64::NAN));
        assert_eq!(
            hashed(Size::Characters(f64::NAN)),
            hashed(Size::Characters(f64::NAN))
        );
    }

    #[test]
    fn lines_with_a_negative_and_a_positive_zero_share_a_number() {
        let line = |zero: f64| LineAttrs {
            size: Some(Size::Characters(zero)),
            ..LineAttrs::default()
        };
        let mut table = LineTable::default();
        assert_eq!(table.id(&line(-0.0)), table.id(&line(0.0)));
    }
}
