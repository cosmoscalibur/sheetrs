//! The attributes that a row or a column has apart from its cells.

use std::collections::HashMap;
use std::hash::{Hash, Hasher};

use crate::digit::DEFAULT_TWIPS as TWIPS_PER_CHARACTER;

const TWIPS_PER_POINT: f64 = 20.0;

const HUNDREDTHS_OF_MILLIMETER_PER_INCH: f64 = 2540.0;

const TWIPS_PER_INCH: f64 = 1440.0;

/// The width in points that `LibreOffice` gives a column whose XLSX width is zero or absent.
const STANDARD_COLUMN_POINTS: f64 = 64.0;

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
    /// The standard width of a column in `LibreOffice`: that of a column of a new document, and of a
    /// column of a sheet that has no default width of its own (see
    /// [`SheetView::default_column_width`](crate::SheetView::default_column_width)).
    pub const STANDARD_COLUMN: Self = Self::Points(STANDARD_COLUMN_POINTS);

    /// The size in points. A width in characters is rounded to whole twips, and a width of zero
    /// is the standard width of a column.
    #[must_use]
    pub fn in_points(self) -> f64 {
        self.in_points_with(TWIPS_PER_CHARACTER)
    }

    /// Like [`Size::in_points`], with a digit of `digit` twips: the one of the default font of the
    /// document (see [`Workbook::digit_twips`](crate::Workbook::digit_twips)).
    #[must_use]
    pub fn in_points_with(self, digit: f64) -> f64 {
        match self {
            Self::Points(points) => points + 0.0,
            Self::Characters(0.0) => STANDARD_COLUMN_POINTS,
            Self::Characters(characters) => (characters * digit).round() / TWIPS_PER_POINT,
        }
    }

    /// The size in digits of the default font. A size in points is taken to whole twips, then to
    /// hundredths of a millimeter, divided by the width of a digit and rounded to hundredths, which
    /// is the text of the width that `LibreOffice` writes for it.
    #[must_use]
    pub fn in_characters(self) -> f64 {
        self.in_characters_with(TWIPS_PER_CHARACTER)
    }

    /// Like [`Size::in_characters`], with a digit of `digit` twips.
    #[must_use]
    pub fn in_characters_with(self, digit: f64) -> f64 {
        match self {
            Self::Points(points) => {
                let twips = (points * TWIPS_PER_POINT).round();
                let hundredths =
                    (twips * HUNDREDTHS_OF_MILLIMETER_PER_INCH / TWIPS_PER_INCH).round();
                let digit = digit * HUNDREDTHS_OF_MILLIMETER_PER_INCH / TWIPS_PER_INCH;
                (hundredths / digit * 100.0).round() / 100.0
            }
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

/// Whether a row or a column is shown, and when it is not, what hid it.
///
/// A filter hides the rows that do not meet it, and the functions that leave hidden rows out of
/// what they add up tell those rows from the ones hidden by hand.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq, Hash)]
pub enum LineVisibility {
    /// The line is shown.
    #[default]
    Shown,
    /// The line was hidden by hand.
    Hidden,
    /// A filter hides the line. Only a row can be filtered: a column that is given this stays
    /// hidden by hand.
    Filtered,
}

impl LineVisibility {
    /// Whether the line is not shown, whatever hid it.
    #[must_use]
    pub fn is_hidden(self) -> bool {
        self != Self::Shown
    }

    /// What a line shows as after it is hidden by hand: a line that a filter hides stays as the
    /// filter has it.
    #[must_use]
    pub fn hidden_by_hand(self) -> Self {
        match self {
            Self::Shown | Self::Hidden => Self::Hidden,
            Self::Filtered => Self::Filtered,
        }
    }
}

/// What a row or a column has apart from its cells.
#[derive(Debug, Clone, Default, PartialEq, Eq, Hash)]
pub struct LineAttrs {
    /// Whether the line is shown, hidden by hand or hidden by a filter.
    pub visibility: LineVisibility,
    /// The height of a row or the width of a column, when it has one of its own.
    pub size: Option<Size>,
    /// Whether the size was set, as opposed to fitted to the contents by the program.
    pub custom: bool,
    /// The cell style (see [`Workbook::cell_styles`](crate::Workbook::cell_styles))
    /// that the cells of the line without a style of their own have.
    pub style: Option<u32>,
    /// The attributes of an XLSX package that the model does not interpret, as the package
    /// writes them; an ODS package has none.
    pub extra: String,
}

impl LineAttrs {
    /// Appends an attribute of an XLSX package, as it writes it, to those the model does not
    /// interpret.
    pub fn push_extra(&mut self, attribute: &str) {
        if !self.extra.is_empty() {
            self.extra.push(' ');
        }
        self.extra.push_str(attribute);
    }

    /// Whether the line has nothing that sets it apart from one that has no attributes.
    #[must_use]
    pub fn is_default(&self) -> bool {
        self.visibility == LineVisibility::Shown
            && self.size.is_none()
            && self.style.is_none()
            && self.extra.is_empty()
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

    /// Width in characters and the hundredths of a millimeter that `LibreOffice` 26.8 gives the
    /// column that reads it from an XLSX package.
    const READ: [(f64, u32); 12] = [
        (0.5, 99),
        (8.43, 1651),
        (11.535_156_25, 2258),
        (15.32, 3000),
        (24.0, 4699),
        (34.0, 6657),
        (65.043, 12735),
        (166.2, 32540),
        (177.44, 34742),
        (194.045, 37992),
        (255.0, 49927),
        (5.692_138_31, 1115),
    ];

    /// Hundredths of a millimeter of a column and the width that `LibreOffice` 26.8 writes for it.
    const WRITTEN: [(u32, f64); 12] = [
        (2, 0.01),
        (11, 0.06),
        (191, 0.98),
        (953, 4.87),
        (1651, 8.43),
        (2258, 11.53),
        (3000, 15.32),
        (4500, 22.98),
        (10000, 51.07),
        (30000, 153.22),
        (49927, 255.0),
        (50000, 255.37),
    ];

    fn hundredths(size: Size) -> f64 {
        (size.in_points() * 2540.0 / 72.0).round()
    }

    #[test]
    fn characters_convert_to_hundredths_of_a_millimetre() {
        for (characters, want) in READ {
            assert!(
                (hundredths(Size::Characters(characters)) - f64::from(want)).abs() < 0.5,
                "{characters}"
            );
        }
    }

    #[test]
    fn a_width_of_zero_characters_is_the_standard_width() {
        assert_eq!(hundredths(Size::Characters(0.0)), 2258.0);
        assert_eq!(hundredths(Size::Characters(-0.0)), 2258.0);
    }

    #[test]
    fn points_convert_to_the_width_in_characters_of_the_office() {
        for (width, want) in WRITTEN {
            let points = Size::Points(f64::from(width) * 72.0 / 2540.0);
            assert_eq!(points.in_characters(), want, "{width}");
        }
    }

    #[test]
    fn negative_zero_and_zero_points_are_equal() {
        assert_eq!(Size::Points(-0.0), Size::Points(0.0));
    }

    #[test]
    fn negative_zero_and_zero_points_hash_alike() {
        assert_eq!(hashed(Size::Points(-0.0)), hashed(Size::Points(0.0)));
    }

    #[test]
    fn points_and_characters_of_zero_are_different() {
        assert_ne!(Size::Points(0.0), Size::Characters(0.0));
    }

    #[test]
    fn a_size_of_nan_is_equal_to_itself() {
        assert_eq!(Size::Points(f64::NAN), Size::Points(f64::NAN));
    }

    #[test]
    fn a_size_of_nan_hashes_alike() {
        assert_eq!(
            hashed(Size::Characters(f64::NAN)),
            hashed(Size::Characters(f64::NAN))
        );
    }

    #[test]
    fn negative_and_positive_zero_sizes_share_a_line_id() {
        let line = |zero: f64| LineAttrs {
            size: Some(Size::Characters(zero)),
            ..LineAttrs::default()
        };
        let mut table = LineTable::default();
        assert_eq!(table.id(&line(-0.0)), table.id(&line(0.0)));
    }
}
