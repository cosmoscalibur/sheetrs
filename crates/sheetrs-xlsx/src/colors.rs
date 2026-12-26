//! The colors of the styles part and of the theme, as `LibreOffice` resolves them to the color of
//! a text or of a background.

use std::io::BufRead;

use quick_xml::Reader;
use quick_xml::events::{BytesStart, Event};
use sheetrs_core::Rgb;

use crate::xml::attribute;

mod modifiers;

/// The colors 0 to 63 of an `indexed` color, the palette of ECMA-376 that the office gives.
const PALETTE: [u32; 64] = [
    0x00_0000, 0xFF_FFFF, 0xFF_0000, 0x00_FF00, 0x00_00FF, 0xFF_FF00, 0xFF_00FF, 0x00_FFFF,
    0x00_0000, 0xFF_FFFF, 0xFF_0000, 0x00_FF00, 0x00_00FF, 0xFF_FF00, 0xFF_00FF, 0x00_FFFF,
    0x80_0000, 0x00_8000, 0x00_0080, 0x80_8000, 0x80_0080, 0x00_8080, 0xC0_C0C0, 0x80_8080,
    0x99_99FF, 0x99_3366, 0xFF_FFCC, 0xCC_FFFF, 0x66_0066, 0xFF_8080, 0x00_66CC, 0xCC_CCFF,
    0x00_0080, 0xFF_00FF, 0xFF_FF00, 0x00_FFFF, 0x80_0080, 0x80_0000, 0x00_8080, 0x00_00FF,
    0x00_CCFF, 0xCC_FFFF, 0xCC_FFCC, 0xFF_FF99, 0x99_CCFF, 0xFF_99CC, 0xCC_99FF, 0xFF_CC99,
    0x33_66FF, 0x33_CCCC, 0x99_CC00, 0xFF_CC00, 0xFF_9900, 0xFF_6600, 0x66_6699, 0x96_9696,
    0x00_3366, 0x33_9966, 0x00_3300, 0x33_3300, 0x99_3300, 0x99_3366, 0x33_3399, 0x33_3333,
];

/// The `indexed` colors past the palette that the office gives a color; the others give none.
const SYSTEM_INDEXED: [(u32, u32); 8] = [
    (64, 0x00_0000),
    (65, 0xFF_FFFF),
    (67, 0xEC_E9D8),
    (77, 0x00_0000),
    (78, 0xFF_FFFF),
    (79, 0x00_0000),
    (80, 0xFF_FFE1),
    (81, 0x00_0000),
];

/// The color that the office gives each `val` of a `sysClr` of the theme, whatever its `lastClr`.
const SYSTEM_COLORS: [(&str, u32); 30] = [
    ("scrollBar", 0xD4_D0C8),
    ("background", 0x00_4E98),
    ("activeCaption", 0x00_54E3),
    ("inactiveCaption", 0x7A_96DF),
    ("menu", 0xFF_FFFF),
    ("window", 0xFF_FFFF),
    ("windowFrame", 0x00_0000),
    ("menuText", 0x00_0000),
    ("windowText", 0x00_0000),
    ("captionText", 0xFF_FFFF),
    ("activeBorder", 0xD4_D0C8),
    ("inactiveBorder", 0xD4_D0C8),
    ("appWorkspace", 0x80_8080),
    ("highlight", 0x31_6AC5),
    ("highlightText", 0xFF_FFFF),
    ("btnFace", 0xEC_E9D8),
    ("btnShadow", 0xAC_A899),
    ("grayText", 0xAC_A899),
    ("btnText", 0x00_0000),
    ("inactiveCaptionText", 0xD8_E4F8),
    ("btnHighlight", 0xFF_FFFF),
    ("3dDkShadow", 0x71_6F64),
    ("3dLight", 0xF1_EFE2),
    ("infoText", 0x00_0000),
    ("infoBk", 0xFF_FFE1),
    ("hotLight", 0x00_0080),
    ("gradientActiveCaption", 0x3D_95FF),
    ("gradientInactiveCaption", 0xD8_E4F8),
    ("menuHighlight", 0x31_6AC5),
    ("menuBar", 0xEC_E9D8),
];

/// The elements of the color scheme of a theme in the order of the `theme` numbers of a color.
const THEME_SLOTS: [&str; 12] = [
    "lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6",
    "hlink", "folHlink",
];

/// Where a color of the styles part comes from.
#[derive(Debug, Clone, Copy, PartialEq)]
enum Source {
    Theme(u32),
    Rgb(u32),
    Indexed(u32),
    Auto,
}

/// A `color`, `fgColor` or `bgColor` element of the styles part.
#[derive(Debug, Clone, Copy, PartialEq)]
pub(crate) struct ColorSpec {
    source: Source,
    tint: f64,
}

/// What a color of the styles part gives once the theme and the palette are known.
#[derive(Debug, Clone, Copy, PartialEq)]
enum Resolved {
    Auto,
    Color(u32),
    /// A theme color without a theme, an `indexed` color that the office has no color for.
    Unknown,
}

/// The colors that the `theme` and `indexed` colors of a styles part name.
#[derive(Debug, Default)]
pub(crate) struct Palette {
    /// The colors of the theme, by their `theme` number; `None` without a theme part.
    pub theme: Option<Vec<Option<u32>>>,
    /// Whether the styles part has its own `indexedColors`, with which the office gives no color
    /// to the `indexed` colors 0 to 63.
    pub custom_indexed: bool,
}

/// The color of the element `element` of the part `part`: its `theme`, else its `rgb` (the last
/// six digits of the hexadecimal number), else its `indexed`, else automatic, with its `tint`.
pub(crate) fn parse_color(element: &BytesStart<'_>, part: &str) -> ColorSpec {
    let read = |name: &str| attribute(element, name, part).ok().flatten();
    let number = |name: &str| read(name).and_then(|text| text.trim().parse::<u32>().ok());
    let source = number("theme")
        .map(Source::Theme)
        .or_else(|| {
            read("rgb")
                .and_then(|text| u32::from_str_radix(text.trim(), 16).ok())
                .map(|value| Source::Rgb(value & 0xFF_FFFF))
        })
        .or_else(|| number("indexed").map(Source::Indexed))
        .unwrap_or(Source::Auto);
    let tint = read("tint")
        .and_then(|text| text.trim().parse::<f64>().ok())
        .filter(|tint| tint.is_finite())
        .unwrap_or(0.0);
    ColorSpec { source, tint }
}

impl Palette {
    fn resolve(&self, spec: ColorSpec) -> Resolved {
        let base = match spec.source {
            Source::Auto => return Resolved::Auto,
            Source::Rgb(value) => Some(value),
            Source::Theme(index) => self
                .theme
                .as_ref()
                .and_then(|colors| colors.get(usize::try_from(index).ok()?).copied().flatten()),
            Source::Indexed(index) => match usize::try_from(index) {
                Ok(index) if index < PALETTE.len() => {
                    (!self.custom_indexed).then(|| PALETTE[index])
                }
                _ => SYSTEM_INDEXED
                    .iter()
                    .find(|(known, _)| *known == index)
                    .map(|(_, color)| *color),
            },
        };
        base.map_or(Resolved::Unknown, |color| {
            Resolved::Color(tinted(color, spec.tint))
        })
    }

    /// The color of a text whose font has the color `spec`.
    pub(crate) fn font_color(&self, spec: Option<ColorSpec>) -> Option<Rgb> {
        match self.resolve(spec?) {
            Resolved::Color(color) => Some(Rgb(color)),
            Resolved::Auto | Resolved::Unknown => None,
        }
    }

    /// The color of a background filled with `fill`; `None` when it is transparent.
    pub(crate) fn fill_color(&self, fill: &FillSpec) -> Option<Rgb> {
        let color =
            |spec: Option<ColorSpec>, automatic: u32| match spec.map(|spec| self.resolve(spec)) {
                None | Some(Resolved::Auto) => automatic,
                Some(Resolved::Color(color)) => color,
                Some(Resolved::Unknown) => WHITE,
            };
        match fill {
            FillSpec::Pattern {
                pattern,
                foreground,
                background,
            } => {
                let sixteenths = density(pattern.as_deref().unwrap_or("none"))?;
                let front = color(*foreground, BLACK);
                if sixteenths == 16 {
                    return Some(Rgb(front));
                }
                Some(Rgb(mixed(front, color(*background, WHITE), sixteenths)))
            }
            FillSpec::Gradient(stops) => match stops.as_slice() {
                [first, second, ..] => Some(Rgb(mixed(
                    color(Some(*first), BLACK),
                    color(Some(*second), BLACK),
                    8,
                ))),
                _ => None,
            },
        }
    }
}

const BLACK: u32 = 0x00_0000;
const WHITE: u32 = 0xFF_FFFF;

/// The fill of a `fill` element of the styles part.
#[derive(Debug, Clone, PartialEq)]
pub(crate) enum FillSpec {
    Pattern {
        /// The `patternType`, `None` when it is missing.
        pattern: Option<String>,
        foreground: Option<ColorSpec>,
        background: Option<ColorSpec>,
    },
    /// The colors of the stops of a `gradientFill`, in order.
    Gradient(Vec<ColorSpec>),
}

impl Default for FillSpec {
    fn default() -> Self {
        Self::Pattern {
            pattern: None,
            foreground: None,
            background: None,
        }
    }
}

/// Reads the element `name` of the list of fills of the styles part into `fills`: a `fill` starts
/// a fill, and the `patternFill`, `fgColor`, `bgColor`, `gradientFill` and `color` of a stop
/// inside it describe the last one.
pub(crate) fn read_fill_element(fills: &mut Vec<FillSpec>, name: &str, element: &BytesStart<'_>) {
    if name == "fill" {
        fills.push(FillSpec::default());
        return;
    }
    let Some(fill) = fills.last_mut() else {
        return;
    };
    match (name, fill) {
        ("patternFill", FillSpec::Pattern { pattern, .. }) => {
            *pattern = attribute(element, "patternType", "styles").ok().flatten();
        }
        ("fgColor", FillSpec::Pattern { foreground, .. }) => {
            *foreground = Some(parse_color(element, "styles"));
        }
        ("bgColor", FillSpec::Pattern { background, .. }) => {
            *background = Some(parse_color(element, "styles"));
        }
        ("gradientFill", fill) => *fill = FillSpec::Gradient(Vec::new()),
        ("color", FillSpec::Gradient(stops)) => stops.push(parse_color(element, "styles")),
        _ => {}
    }
}

/// How many sixteenths of the color of the foreground the office takes for a pattern; `None` for
/// `none`, which is no fill. A word that is not a pattern is `solid`.
fn density(pattern: &str) -> Option<u32> {
    Some(match pattern {
        "none" => return None,
        "gray0625" => 1,
        "gray125" => 2,
        "lightGray" | "lightHorizontal" | "lightVertical" | "lightDown" | "lightUp" => 4,
        "lightTrellis" => 6,
        "lightGrid" => 7,
        "mediumGray" | "darkHorizontal" | "darkVertical" | "darkDown" | "darkUp" | "darkGrid" => 8,
        "darkGray" | "darkTrellis" => 12,
        _ => 16,
    })
}

/// `background` moved towards `foreground` by `sixteenths`, each channel truncated towards the
/// background.
fn mixed(foreground: u32, background: u32, sixteenths: u32) -> u32 {
    let channel = |shift: u32| {
        let front = i64::from((foreground >> shift) & 0xFF);
        let back = i64::from((background >> shift) & 0xFF);
        let value = back + (front - back) * i64::from(sixteenths) / 16;
        u32::try_from(value.clamp(0, 255)).unwrap_or(0) << shift
    };
    channel(16) | channel(8) | channel(0)
}

/// `color` with its luminance moved by `tint`: towards white by that share for a positive tint,
/// towards black for a negative one, in the hue, saturation and luminance of the color.
fn tinted(color: u32, tint: f64) -> u32 {
    if tint.abs() < f64::EPSILON {
        return color;
    }
    modifiers::lightened(color, tint)
}

/// The colors of the color scheme of the theme part `source`, by their `theme` number: an
/// `srgbClr`, or a `sysClr` as the office has the system colors (its `lastClr` for a name that it
/// does not know), with the changes of its children. `None` when the part is not XML.
pub(crate) fn parse_theme<R: BufRead>(source: R) -> Option<Vec<Option<u32>>> {
    let mut reader = Reader::from_reader(source);
    let mut buffer = Vec::new();
    let mut colors = vec![None; THEME_SLOTS.len()];
    let mut slot: Option<usize> = None;
    let mut in_scheme = false;
    let mut changed: Option<ChangedColor> = None;
    loop {
        buffer.clear();
        let event = reader.read_event_into(&mut buffer).ok()?;
        let opens = matches!(event, Event::Start(_));
        match event {
            Event::Start(element) | Event::Empty(element) if changed.is_some() => {
                if let Some(color) = &mut changed {
                    color.read_element(&element, opens);
                }
            }
            Event::End(_) if changed.is_some() => {
                if let Some(color) = &mut changed
                    && let Some(depth) = color.depth.checked_sub(1)
                {
                    color.depth = depth;
                } else if let Some(color) = changed.take()
                    && let Some(entry) = colors.get_mut(color.slot)
                {
                    *entry = Some(modifiers::modified(color.base, &color.changes));
                }
            }
            Event::Start(element) if element.local_name().as_ref() == "clrScheme" => {
                in_scheme = true;
            }
            Event::End(element) if element.local_name().as_ref() == "clrScheme" => {
                return Some(colors);
            }
            Event::Start(element) | Event::Empty(element) if in_scheme => {
                let name = element.local_name();
                if let Some(found) = THEME_SLOTS.iter().position(|known| *known == name.as_ref()) {
                    slot = Some(found);
                    continue;
                }
                let Some(index) = slot else { continue };
                let Some(entry) = colors.get_mut(index).filter(|entry| entry.is_none()) else {
                    continue;
                };
                *entry = base_color(&element);
                if opens && let Some(base) = *entry {
                    changed = Some(ChangedColor {
                        slot: index,
                        base,
                        changes: Vec::new(),
                        depth: 0,
                    });
                }
            }
            Event::End(element)
                if in_scheme && THEME_SLOTS.contains(&element.local_name().as_ref()) =>
            {
                slot = None;
            }
            Event::Eof => return Some(colors),
            _ => {}
        }
    }
}

/// The color of an `srgbClr` or a `sysClr` of a theme, without its changes.
fn base_color(element: &BytesStart<'_>) -> Option<u32> {
    let read = |name: &str| attribute(element, name, "theme").ok().flatten();
    let hex = |text: String| u32::from_str_radix(text.trim(), 16).ok();
    let color = match element.local_name().as_ref() {
        "srgbClr" => read("val").and_then(hex),
        "sysClr" => {
            let value = read("val").unwrap_or_default();
            SYSTEM_COLORS
                .iter()
                .find(|(name, _)| *name == value)
                .map(|(_, color)| *color)
                .or_else(|| read("lastClr").and_then(hex))
        }
        _ => None,
    };
    color.map(|color| color & 0xFF_FFFF)
}

/// The element of a theme color being read, whose children change it.
struct ChangedColor {
    slot: usize,
    base: u32,
    /// The name and `val` of each child.
    changes: Vec<(String, i64)>,
    /// How many elements below the color are open.
    depth: usize,
}

impl ChangedColor {
    fn read_element(&mut self, element: &BytesStart<'_>, opens: bool) {
        if self.depth == 0 {
            let value = attribute(element, "val", "theme")
                .ok()
                .flatten()
                .and_then(|text| text.trim().parse::<i32>().ok());
            self.changes.push((
                element.local_name().as_ref().to_owned(),
                value.map_or(0, i64::from),
            ));
        }
        if opens {
            self.depth += 1;
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn tints_move_the_lightness() {
        for (color, tint, expected) in [
            (0x44_72C4, 0.399_975_585_192_419_2, 0x8F_AADC),
            (0x44_72C4, -0.249_977_111_117_893, 0x2F_5597),
            (0x00_0000, 0.499_984_740_745_262, 0x7F_7F7F),
            (0xFF_FFFF, -0.149_998_474_074_526_2, 0xD9_D9D9),
            (0xED_7D31, 0.799_981_688_894_314_4, 0xFB_E5D6),
            (0x70_AD47, -0.499_984_740_745_262, 0x38_5724),
            (0x44_72C4, 0.599_993_896_298_104_9, 0xB4_C7E7),
            (0x44_72C4, 1.0, 0xFF_FFFF),
            (0x44_72C4, -1.0, 0x00_0000),
            (0x44_72C4, 0.5, 0xA1_B8E1),
            (0xFF_0000, 0.5, 0xFF_8080),
        ] {
            assert_eq!(tinted(color, tint), expected, "{color:06X} {tint}");
        }
    }

    #[test]
    fn theme_colors_are_read_with_and_without_children() {
        let theme = r#"<a:theme xmlns:a="m"><a:themeElements><a:clrScheme name="T"><a:dk1><a:srgbClr val="1F497D"></a:srgbClr></a:dk1><a:lt1><a:sysClr val="window" lastClr="000000"><a:alpha val="1"/></a:sysClr></a:lt1><a:dk2><a:srgbClr val="44546A"/></a:dk2></a:clrScheme></a:themeElements></a:theme>"#;
        let colors = parse_theme(theme.as_bytes()).unwrap_or_default();
        assert_eq!(
            &colors[..4],
            &[Some(0xFF_FFFF), Some(0x1F_497D), None, Some(0x44_546A)]
        );
    }

    #[test]
    fn the_changes_of_a_theme_color_give_the_colors_of_the_office() {
        for (changes, expected) in [
            (r#"<a:lumMod val="50000"/>"#, 0x20_3864),
            (
                r#"<a:lumMod val="50000"/><a:lumOff val="50000"/>"#,
                0xA1_B8E1,
            ),
            (r#"<a:shade val="50000"/>"#, 0x32_5490),
            (r#"<a:tint val="50000"/>"#, 0xC0_C8E3),
            (r#"<a:satMod val="50000"/>"#, 0x64_7BA4),
            (r#"<a:alpha val="50000"/>"#, 0x44_72C4),
        ] {
            let theme = format!(
                r#"<a:theme xmlns:a="m"><a:clrScheme name="T"><a:dk1><a:srgbClr val="4472C4">{changes}</a:srgbClr></a:dk1></a:clrScheme></a:theme>"#
            );
            let colors = parse_theme(theme.as_bytes()).unwrap_or_default();
            assert_eq!(colors.get(1), Some(&Some(expected)), "{changes}");
        }
    }

    #[test]
    fn only_the_children_of_a_theme_color_change_it() {
        let theme = r#"<a:theme xmlns:a="m"><a:clrScheme name="T"><a:dk1><a:srgbClr val="4472C4"/><a:tint val="50000"/></a:dk1><a:lt1><a:srgbClr val="4472C4"><a:alpha val="1"><a:inv/></a:alpha></a:srgbClr><a:srgbClr val="000000"><a:inv/></a:srgbClr></a:lt1><a:dk2><a:sysClr val="window"><a:lumMod val="50000"/></a:sysClr></a:dk2></a:clrScheme></a:theme>"#;
        let colors = parse_theme(theme.as_bytes()).unwrap_or_default();
        assert_eq!(
            &colors[..4],
            &[Some(0x44_72C4), Some(0x44_72C4), None, Some(0x80_8080)]
        );
    }

    #[test]
    fn patterns_mix_towards_the_foreground() {
        assert_eq!(mixed(0xFF_0000, 0x00_00FF, 12), 0xBF_0040);
        assert_eq!(mixed(0x00_0000, 0xFF_FFFF, 2), 0xE0_E0E0);
        assert_eq!(mixed(0x00_0000, 0xFF_FFFF, 7), 0x90_9090);
    }
}
