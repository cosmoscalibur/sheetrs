//! The colors of the text and of the background of the cells of an XLSX: the colors of the fonts
//! and fills of the styles part, with the theme, the palette, the tint and the patterns, as the
//! office loads them.

use std::error::Error as StdError;
use std::fmt::Write as _;
use std::io::Cursor;
use std::path::PathBuf;

use sheetrs_core::{CellPos, Workbook};

const MAIN_NS: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const REL_NS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const WORK: &str = env!("CARGO_TARGET_TMPDIR");

fn package(parts: &[(&str, String)]) -> Result<Cursor<Vec<u8>>, Box<dyn StdError>> {
    use std::io::Write as _;
    let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let options =
        zip::write::SimpleFileOptions::default().compression_method(zip::CompressionMethod::Stored);
    for (name, content) in parts {
        writer.start_file(*name, options)?;
        writer.write_all(content.as_bytes())?;
    }
    Ok(writer.finish()?)
}

fn rels_xml(relationships: &str) -> String {
    format!(
        r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{relationships}</Relationships>"#
    )
}
/// The columns of the window that the cells of a case fill, row after row.
const COLUMNS: usize = 12;

/// The theme of the cases, with a system color for its first two entries.
const THEME: &str = r#"<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="T"><a:themeElements><a:clrScheme name="T"><a:dk1><a:sysClr val="windowText" lastClr="111111"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FEFEFE"/></a:lt1><a:dk2><a:srgbClr val="44546A"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2><a:accent1><a:srgbClr val="4472C4"/></a:accent1><a:accent2><a:srgbClr val="ED7D31"/></a:accent2><a:accent3><a:srgbClr val="A5A5A5"/></a:accent3><a:accent4><a:srgbClr val="FFC000"/></a:accent4><a:accent5><a:srgbClr val="5B9BD5"/></a:accent5><a:accent6><a:srgbClr val="70AD47"/></a:accent6><a:hlink><a:srgbClr val="0563C1"/></a:hlink><a:folHlink><a:srgbClr val="954F72"/></a:folHlink></a:clrScheme></a:themeElements></a:theme>"#;

/// The names of the system colors of a theme.
const SYSTEM: [&str; 31] = [
    "scrollBar",
    "background",
    "activeCaption",
    "inactiveCaption",
    "menu",
    "window",
    "windowFrame",
    "menuText",
    "windowText",
    "captionText",
    "activeBorder",
    "inactiveBorder",
    "appWorkspace",
    "highlight",
    "highlightText",
    "btnFace",
    "btnShadow",
    "grayText",
    "btnText",
    "inactiveCaptionText",
    "btnHighlight",
    "3dDkShadow",
    "3dLight",
    "infoText",
    "infoBk",
    "hotLight",
    "gradientActiveCaption",
    "gradientInactiveCaption",
    "menuHighlight",
    "menuBar",
    "bogus",
];

/// What the styles part of a case holds: the `color` of each font, each `fill`, the font and fill of
/// each entry of `cellStyleXfs`, and of each `xf` of `cellXfs` its font, fill and base entry.
#[derive(Clone, Default)]
struct Case {
    fonts: Vec<String>,
    fills: Vec<String>,
    style_xfs: Vec<(u32, u32)>,
    xfs: Vec<(u32, u32, u32)>,
    theme: Option<String>,
    /// What the styles part has after `cellXfs`.
    tail: String,
}

/// The font colors that the cases try: every kind of color, with and without a tint.
fn font_colors() -> Vec<String> {
    let mut colors: Vec<String> = [
        r#"<color theme="1"/>"#,
        r#"<color rgb="FFFF0000"/>"#,
        r#"<color rgb="00FF0000"/>"#,
        r#"<color rgb="FF0000"/>"#,
        r#"<color rgb="ff00ff00"/>"#,
        r#"<color auto="1"/>"#,
        "",
        r#"<color theme="4" tint="0.39997558519241921"/>"#,
        r#"<color theme="4" tint="-0.249977111117893"/>"#,
        r#"<color theme="1" tint="0.499984740745262"/>"#,
        r#"<color theme="0" tint="-0.14999847407452621"/>"#,
        r#"<color theme="5" tint="0.79998168889431442"/>"#,
        r#"<color theme="9" tint="-0.499984740745262"/>"#,
        r#"<color theme="4" tint="1"/>"#,
        r#"<color theme="4" tint="-1"/>"#,
        r#"<color theme="4" tint="0.5"/>"#,
        r#"<color theme="7" tint="-0.1"/>"#,
        r#"<color theme="8" tint="0.2"/>"#,
        r#"<color indexed="65" tint="-0.5"/>"#,
        r#"<color rgb="FFFF0000" tint="0.5"/>"#,
        r#"<color rgb="FF123456" theme="4"/>"#,
        r#"<color rgb="FF00FF00" indexed="10"/>"#,
        r#"<color indexed="12" rgb="FF00FF00"/>"#,
        r#"<color auto="1" rgb="FF00FF00"/>"#,
        r#"<color theme="4" auto="1"/>"#,
        r#"<color indexed="12" theme="4"/>"#,
        r#"<color indexed="12" auto="1"/>"#,
    ]
    .into_iter()
    .map(str::to_owned)
    .collect();
    colors.extend((0..=13).map(|index| format!(r#"<color theme="{index}"/>"#)));
    colors.extend((0..=100).map(|index| format!(r#"<color indexed="{index}"/>"#)));
    colors
}

/// The style of the first font whose element is `color`: the one that the cases give to the cell of
/// that style.
fn font_index(color: &str) -> usize {
    font_colors()
        .iter()
        .position(|known| known == color)
        .unwrap_or_else(|| panic!("no font of color {color}"))
}

/// The style of the fill whose element is `fill`.
fn fill_index(fill: &str) -> usize {
    fills()
        .iter()
        .position(|known| known == fill)
        .unwrap_or_else(|| panic!("no fill {fill}"))
}

/// The fills that the cases try: every pattern, the default colors, a gradient.
fn fills() -> Vec<String> {
    let mut fills: Vec<String> = vec![
        r#"<patternFill patternType="none"/>"#.to_owned(),
        r#"<patternFill patternType="gray125"/>"#.to_owned(),
    ];
    for pattern in [
        "solid",
        "mediumGray",
        "darkGray",
        "lightGray",
        "darkHorizontal",
        "darkVertical",
        "darkDown",
        "darkUp",
        "darkGrid",
        "darkTrellis",
        "lightHorizontal",
        "lightVertical",
        "lightDown",
        "lightUp",
        "lightGrid",
        "lightTrellis",
        "gray125",
        "gray0625",
        "bogus",
    ] {
        fills.push(format!(
            r#"<patternFill patternType="{pattern}"><fgColor rgb="FFFF0000"/><bgColor rgb="FF0000FF"/></patternFill>"#
        ));
        fills.push(format!(r#"<patternFill patternType="{pattern}"/>"#));
    }
    fills.extend(
        [
            r#"<patternFill patternType="solid"><fgColor theme="4" tint="0.59999389629810485"/><bgColor indexed="64"/></patternFill>"#,
            r#"<patternFill patternType="solid"><fgColor indexed="64"/></patternFill>"#,
            r#"<patternFill patternType="solid"><fgColor indexed="65"/></patternFill>"#,
            r#"<patternFill patternType="solid"><fgColor auto="1"/></patternFill>"#,
            r#"<patternFill patternType="solid"><fgColor indexed="100"/></patternFill>"#,
            r#"<patternFill patternType="solid"><fgColor theme="13"/></patternFill>"#,
            r#"<patternFill patternType="solid"><fgColor rgb="00FF0000"/></patternFill>"#,
            r#"<patternFill patternType="solid"><bgColor rgb="FFFF0000"/></patternFill>"#,
            r#"<patternFill><fgColor rgb="FFFF0000"/></patternFill>"#,
            r#"<patternFill patternType="darkGray"><fgColor rgb="FFFF0000"/><bgColor indexed="64"/></patternFill>"#,
            r#"<patternFill patternType="darkGray"><fgColor rgb="FFFF0000"/><bgColor indexed="65"/></patternFill>"#,
            r#"<patternFill patternType="darkGray"><fgColor rgb="FFFF0000"/><bgColor auto="1"/></patternFill>"#,
            r#"<patternFill patternType="darkGray"><fgColor auto="1"/><bgColor rgb="FF0000FF"/></patternFill>"#,
            r#"<patternFill patternType="darkGray"><fgColor theme="4"/><bgColor rgb="FFFF0000"/></patternFill>"#,
            r#"<patternFill patternType="darkGray"><fgColor indexed="10"/><bgColor rgb="FFFF0000"/></patternFill>"#,
            r#"<patternFill patternType="darkGray"><fgColor theme="4" tint="0.5"/><bgColor theme="1"/></patternFill>"#,
            r#"<gradientFill degree="90"><stop position="0"><color rgb="FFFF0000"/></stop><stop position="1"><color rgb="FF0000FF"/></stop></gradientFill>"#,
            r#"<gradientFill degree="90"><stop position="0"><color rgb="FFFF0000"/></stop><stop position="0.5"><color rgb="FF00FF00"/></stop><stop position="1"><color rgb="FF0000FF"/></stop></gradientFill>"#,
            r#"<gradientFill type="path"><stop position="0"><color rgb="FFFF0000"/></stop><stop position="1"><color rgb="FF0000FF"/></stop></gradientFill>"#,
            r#"<gradientFill><stop position="0"><color rgb="FFFF0000"/></stop></gradientFill>"#,
        ]
        .map(str::to_owned),
    );
    fills
}

/// A case whose `xf` each have one font, then one fill, of the lists, over the default style.
fn sweep(theme: bool, tail: &str) -> Case {
    let (fonts, fills) = (font_colors(), fills());
    let mut xfs = vec![(0, 0, 0)];
    xfs.extend(
        (1..fonts.len()).map(|font| (u32::try_from(font).expect("an index of style"), 0, 0)),
    );
    xfs.extend(
        (1..fills.len()).map(|fill| (0, u32::try_from(fill).expect("an index of style"), 0)),
    );
    Case {
        fonts,
        fills,
        style_xfs: vec![(0, 0)],
        xfs,
        theme: theme.then(|| THEME.to_owned()),
        tail: tail.to_owned(),
    }
}

/// A case of the bases of `xf`: the font and fill of an `xf` against those of its entry of
/// `cellStyleXfs` and those of the default style, with the first font red and the first fill yellow.
fn bases() -> Case {
    let fonts = [
        r#"<color rgb="FFFF0000"/>"#,
        r#"<color theme="1"/>"#,
        r#"<color rgb="FFFF0000"/>"#,
        r#"<color rgb="FF0000FF"/>"#,
    ];
    let fills = [
        r#"<patternFill patternType="solid"><fgColor rgb="FFFFFF00"/></patternFill>"#,
        r#"<patternFill patternType="gray125"/>"#,
        r#"<patternFill patternType="solid"><fgColor rgb="FF00FF00"/></patternFill>"#,
        r#"<patternFill patternType="solid"><fgColor rgb="FFFF0000"/></patternFill>"#,
    ];
    Case {
        fonts: fonts.map(str::to_owned).to_vec(),
        fills: fills.map(str::to_owned).to_vec(),
        style_xfs: vec![(0, 0), (3, 0), (0, 2), (2, 3)],
        xfs: vec![
            (0, 0, 0),
            (2, 0, 0),
            (3, 0, 1),
            (0, 0, 1),
            (1, 0, 0),
            (0, 0, 2),
            (0, 2, 2),
            (0, 3, 0),
            (2, 0, 2),
            (2, 0, 1),
            (2, 3, 3),
            (0, 0, 3),
            (1, 1, 3),
            (0, 0, 9),
            (9, 9, 0),
        ],
        theme: Some(THEME.to_owned()),
        tail: String::new(),
    }
}

/// A case whose theme has the system color `SYSTEM[first + slot]` in each of its entries, read
/// by the fonts of the `theme` numbers 0 to 11.
fn system_colors(first: usize) -> Case {
    let slots = [
        "dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5",
        "accent6", "hlink", "folHlink",
    ];
    let mut scheme = String::new();
    for (index, slot) in slots.iter().enumerate() {
        let name = SYSTEM[(first + index) % SYSTEM.len()];
        write!(
            scheme,
            r#"<a:{slot}><a:sysClr val="{name}" lastClr="0A0B0C"/></a:{slot}>"#
        )
        .unwrap_or_default();
    }
    let theme = format!(
        r#"<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="T"><a:themeElements><a:clrScheme name="T">{scheme}</a:clrScheme></a:themeElements></a:theme>"#
    );
    let mut fonts = vec![String::new()];
    fonts.extend((0..12).map(|index| format!(r#"<color theme="{index}"/>"#)));
    Case {
        xfs: (0..13).map(|font| (font, 0, 0)).collect(),
        fonts,
        fills: vec![r#"<patternFill patternType="none"/>"#.to_owned()],
        style_xfs: vec![(0, 0)],
        theme: Some(theme),
        tail: String::new(),
    }
}

fn cases() -> Vec<(String, Case)> {
    let mut palette = String::new();
    for index in 0..64 {
        write!(
            palette,
            r#"<rgbColor rgb="FF{:02X}80{:02X}"/>"#,
            index * 4,
            255 - index
        )
        .unwrap_or_default();
    }
    vec![
        ("theme".to_owned(), sweep(true, "")),
        ("no_theme".to_owned(), sweep(false, "")),
        (
            "palette".to_owned(),
            sweep(
                true,
                &format!("<colors><indexedColors>{palette}</indexedColors></colors>"),
            ),
        ),
        ("bases".to_owned(), bases()),
        (
            "first_xf_colored".to_owned(),
            Case {
                xfs: [(3, 2, 0)]
                    .into_iter()
                    .chain(bases().xfs.into_iter().skip(1))
                    .collect(),
                ..bases()
            },
        ),
        ("system_0".to_owned(), system_colors(0)),
        ("system_12".to_owned(), system_colors(12)),
        ("system_24".to_owned(), system_colors(24)),
    ]
}

fn book(case: &Case) -> Result<Cursor<Vec<u8>>, Box<dyn StdError>> {
    let mut styles = format!(r#"<styleSheet xmlns="{MAIN_NS}"><fonts>"#);
    for color in &case.fonts {
        write!(
            styles,
            r#"<font><sz val="11"/>{color}<name val="Calibri"/></font>"#
        )?;
    }
    styles.push_str("</fonts><fills>");
    for fill in &case.fills {
        write!(styles, "<fill>{fill}</fill>")?;
    }
    styles.push_str("</fills><borders><border/></borders><cellStyleXfs>");
    for (font, fill) in &case.style_xfs {
        write!(
            styles,
            r#"<xf numFmtId="0" fontId="{font}" fillId="{fill}" borderId="0"/>"#
        )?;
    }
    styles.push_str("</cellStyleXfs><cellXfs>");
    for (font, fill, base) in &case.xfs {
        write!(
            styles,
            r#"<xf numFmtId="0" fontId="{font}" fillId="{fill}" borderId="0" xfId="{base}"/>"#
        )?;
    }
    write!(styles, "</cellXfs>{}</styleSheet>", case.tail)?;
    let mut rows = String::new();
    for row in 0..case.xfs.len().div_ceil(COLUMNS) {
        write!(rows, r#"<row r="{}">"#, row + 1)?;
        for col in 0..COLUMNS {
            let style = row * COLUMNS + col;
            if style < case.xfs.len() {
                let letter = char::from(b'A' + u8::try_from(col)?);
                write!(
                    rows,
                    r#"<c r="{letter}{}" s="{style}"><v>1</v></c>"#,
                    row + 1
                )?;
            }
        }
        rows.push_str("</row>");
    }
    // The last cell of the window has no style.
    rows.push_str(r#"<row r="30"><c r="L30"><v>1</v></c></row>"#);
    let mut relationships = format!(
        r#"<Relationship Id="rId1" Type="{REL_NS}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="{REL_NS}/styles" Target="styles.xml"/>"#
    );
    let mut parts = vec![
        (
            "[Content_Types].xml",
            r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/><Override PartName="/xl/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/></Types>"#.to_owned(),
        ),
        (
            "_rels/.rels",
            rels_xml(&format!(
                r#"<Relationship Id="rId1" Type="{REL_NS}/officeDocument" Target="xl/workbook.xml"/>"#
            )),
        ),
        (
            "xl/workbook.xml",
            format!(r#"<workbook xmlns="{MAIN_NS}" xmlns:r="{REL_NS}"><sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets></workbook>"#),
        ),
        (
            "xl/worksheets/sheet1.xml",
            format!(r#"<worksheet xmlns="{MAIN_NS}"><sheetData>{rows}</sheetData></worksheet>"#),
        ),
        ("xl/styles.xml", styles),
    ];
    if let Some(theme) = &case.theme {
        write!(
            relationships,
            r#"<Relationship Id="rId3" Type="{REL_NS}/theme" Target="theme/theme1.xml"/>"#
        )?;
        parts.push(("xl/theme/theme1.xml", theme.clone()));
    }
    parts.push(("xl/_rels/workbook.xml.rels", rels_xml(&relationships)));
    package(&parts)
}

fn read(name: &str) -> Result<Workbook, Box<dyn StdError>> {
    let (_, case) = cases()
        .into_iter()
        .find(|(found, _)| found == name)
        .ok_or("no such case")?;
    Ok(sheetrs_xlsx::read(book(&case)?)?)
}

/// The position of the cell of the case whose style is `style`.
fn cell_of(style: usize) -> CellPos {
    CellPos {
        row: u32::try_from(style / COLUMNS).expect("a style that fits a row"),
        col: u32::try_from(style % COLUMNS).expect("a style that fits a column"),
    }
}

/// The colors of the text and background of the cell whose style is `style`.
fn colors(workbook: &Workbook, style: usize) -> (Option<u32>, Option<u32>) {
    let pos = cell_of(style);
    (
        workbook.font_color_of(0, pos).map(|color| color.0),
        workbook.background_of(0, pos).map(|color| color.0),
    )
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn colors_read_as_the_oracle() -> Result<(), Box<dyn StdError>> {
    let directory = PathBuf::from(WORK).join("colors");
    std::fs::create_dir_all(&directory)?;
    let mut paths = Vec::new();
    let mut models = Vec::new();
    for (name, case) in cases() {
        let bytes = book(&case)?.into_inner();
        let path = directory.join(format!("{name}.xlsx"));
        std::fs::write(&path, &bytes)?;
        paths.push(path);
        let workbook = sheetrs_xlsx::read(Cursor::new(bytes))?;
        models.push((
            name,
            sheetrs_testkit::lint_data::lines(&workbook, str::to_owned),
        ));
    }
    let dumps = sheetrs_testkit::lint_data::dump(&paths)?;
    let colors = |lines: &[String]| -> Vec<String> {
        lines
            .iter()
            .filter(|line| line.starts_with("color\t"))
            .cloned()
            .collect()
    };
    for ((name, model), oracle) in models.iter().zip(&dumps) {
        let (model, oracle) = (colors(model), colors(oracle));
        assert!(!oracle.is_empty(), "{name}");
        assert_eq!(model, oracle, "{name}");
    }
    Ok(())
}

/// The color of the text of the font at `font` of `font_colors`, in the workbook of the case `theme`.
fn theme_font(workbook: &Workbook, font: usize) -> Option<u32> {
    colors(workbook, font).0
}

#[test]
fn the_font_of_the_default_style_has_no_color() -> Result<(), Box<dyn StdError>> {
    let workbook = read("theme")?;
    assert_eq!(theme_font(&workbook, 0), None);
    Ok(())
}

#[test]
fn a_font_color_reads_its_rgb_without_its_alpha() -> Result<(), Box<dyn StdError>> {
    let workbook = read("theme")?;
    assert_eq!(theme_font(&workbook, 1), Some(0xFF_0000));
    assert_eq!(theme_font(&workbook, 2), Some(0xFF_0000));
    assert_eq!(theme_font(&workbook, 3), Some(0xFF_0000));
    Ok(())
}

#[test]
fn a_font_color_of_a_theme_color_without_the_tint_is_not_read() -> Result<(), Box<dyn StdError>> {
    let workbook = read("theme")?;
    assert_eq!(theme_font(&workbook, 5), None);
    Ok(())
}

#[test]
fn a_font_color_of_another_theme_color_is_not_read() -> Result<(), Box<dyn StdError>> {
    let workbook = read("theme")?;
    assert_eq!(theme_font(&workbook, 6), None);
    Ok(())
}

#[test]
fn a_font_color_reads_its_theme_with_a_positive_tint() -> Result<(), Box<dyn StdError>> {
    let workbook = read("theme")?;
    assert_eq!(theme_font(&workbook, 7), Some(0x8F_AADC));
    Ok(())
}

#[test]
fn a_font_color_reads_its_theme_with_a_negative_tint() -> Result<(), Box<dyn StdError>> {
    let workbook = read("theme")?;
    assert_eq!(theme_font(&workbook, 9), Some(0x7F_7F7F));
    Ok(())
}

#[test]
fn a_font_color_takes_theme_over_rgb_and_rgb_over_indexed_and_any_over_auto()
-> Result<(), Box<dyn StdError>> {
    let workbook = read("theme")?;
    assert_eq!(theme_font(&workbook, 20), Some(0x44_72C4));
    assert_eq!(theme_font(&workbook, 21), Some(0x00_FF00));
    assert_eq!(theme_font(&workbook, 23), Some(0x00_FF00));
    Ok(())
}

#[test]
fn the_first_color_of_a_theme_is_the_light_system_one() -> Result<(), Box<dyn StdError>> {
    let workbook = read("theme")?;
    let first_theme = font_index(r#"<color theme="0"/>"#);
    assert_eq!(theme_font(&workbook, first_theme), Some(0xFF_FFFF));
    Ok(())
}

#[test]
fn the_second_color_of_a_theme_is_the_dark_system_one() -> Result<(), Box<dyn StdError>> {
    let workbook = read("theme")?;
    let first_theme = font_index(r#"<color theme="0"/>"#);
    assert_eq!(theme_font(&workbook, first_theme + 1), Some(0x00_0000));
    Ok(())
}

#[test]
fn the_third_color_of_a_theme_is_the_second_light_one() -> Result<(), Box<dyn StdError>> {
    let workbook = read("theme")?;
    let first_theme = font_index(r#"<color theme="0"/>"#);
    assert_eq!(theme_font(&workbook, first_theme + 2), Some(0xE7_E6E6));
    Ok(())
}

#[test]
fn the_fourth_color_of_a_theme_is_the_second_dark_one() -> Result<(), Box<dyn StdError>> {
    let workbook = read("theme")?;
    let first_theme = font_index(r#"<color theme="0"/>"#);
    assert_eq!(theme_font(&workbook, first_theme + 3), Some(0x44_546A));
    Ok(())
}

#[test]
fn a_theme_color_past_the_theme_is_not_read() -> Result<(), Box<dyn StdError>> {
    let workbook = read("theme")?;
    let first_theme = font_index(r#"<color theme="0"/>"#);
    assert_eq!(theme_font(&workbook, first_theme + 12), None);
    Ok(())
}

#[test]
fn an_indexed_font_color_reads_the_palette_of_the_office() -> Result<(), Box<dyn StdError>> {
    let workbook = read("theme")?;
    let first_indexed = font_index(r#"<color indexed="0"/>"#);
    assert_eq!(theme_font(&workbook, first_indexed + 10), Some(0xFF_0000));
    Ok(())
}

#[test]
fn the_last_indexed_font_color_of_the_palette_is_read() -> Result<(), Box<dyn StdError>> {
    let workbook = read("theme")?;
    let first_indexed = font_index(r#"<color indexed="0"/>"#);
    assert_eq!(theme_font(&workbook, first_indexed + 63), Some(0x33_3333));
    Ok(())
}

#[test]
fn the_first_indexed_font_color_past_the_palette_is_the_system_text()
-> Result<(), Box<dyn StdError>> {
    let workbook = read("theme")?;
    let first_indexed = font_index(r#"<color indexed="0"/>"#);
    assert_eq!(theme_font(&workbook, first_indexed + 64), Some(0x00_0000));
    Ok(())
}

#[test]
fn an_indexed_font_color_between_the_system_ones_is_not_read() -> Result<(), Box<dyn StdError>> {
    let workbook = read("theme")?;
    let first_indexed = font_index(r#"<color indexed="0"/>"#);
    assert_eq!(theme_font(&workbook, first_indexed + 66), None);
    Ok(())
}

#[test]
fn the_indexed_font_color_of_the_tooltip_is_read() -> Result<(), Box<dyn StdError>> {
    let workbook = read("theme")?;
    let first_indexed = font_index(r#"<color indexed="0"/>"#);
    assert_eq!(theme_font(&workbook, first_indexed + 80), Some(0xFF_FFE1));
    Ok(())
}

#[test]
fn a_theme_color_without_a_theme_is_unknown() -> Result<(), Box<dyn StdError>> {
    let first_theme = font_index(r#"<color theme="0"/>"#);
    let workbook = read("no_theme")?;
    assert_eq!(colors(&workbook, first_theme + 4).0, None);
    Ok(())
}

#[test]
fn a_fill_of_a_color_that_is_not_known_is_white() -> Result<(), Box<dyn StdError>> {
    let fonts = font_colors().len();
    let workbook = read("no_theme")?;
    let solid_theme = fonts - 1
        + fills()
            .iter()
            .position(|fill| fill.contains("tint=\"0.5999"))
            .expect("a fill with that tint");
    assert_eq!(colors(&workbook, solid_theme).1, Some(0xFF_FFFF));
    Ok(())
}

#[test]
fn a_palette_of_the_file_replaces_the_indexed_colors_it_defines() -> Result<(), Box<dyn StdError>> {
    let first_indexed = font_index(r#"<color indexed="0"/>"#);
    let workbook = read("palette")?;
    assert_eq!(colors(&workbook, first_indexed + 64).0, Some(0x00_0000));
    Ok(())
}

#[test]
fn a_palette_of_the_file_gives_no_color_to_the_indexed_colors_it_does_not_define()
-> Result<(), Box<dyn StdError>> {
    let first_indexed = font_index(r#"<color indexed="0"/>"#);
    let workbook = read("palette")?;
    assert_eq!(colors(&workbook, first_indexed + 10).0, None);
    Ok(())
}

#[test]
fn the_pattern_none_has_no_background() -> Result<(), Box<dyn StdError>> {
    let workbook = read("theme")?;
    let fonts = font_colors().len();
    let fill = |fill: &str| colors(&workbook, fonts - 1 + fill_index(fill)).1;
    assert_eq!(fill(r#"<patternFill patternType="none"/>"#), None);
    Ok(())
}

#[test]
fn the_pattern_gray125_mixes_to_light_gray() -> Result<(), Box<dyn StdError>> {
    let workbook = read("theme")?;
    let fonts = font_colors().len();
    let fill = |fill: &str| colors(&workbook, fonts - 1 + fill_index(fill)).1;
    assert_eq!(
        fill(r#"<patternFill patternType="gray125"/>"#),
        Some(0xE0_E0E0)
    );
    Ok(())
}

#[test]
fn a_dark_gray_pattern_mixes_its_two_colors() -> Result<(), Box<dyn StdError>> {
    let workbook = read("theme")?;
    let fonts = font_colors().len();
    let fill = |fill: &str| colors(&workbook, fonts - 1 + fill_index(fill)).1;
    assert_eq!(
        fill(
            r#"<patternFill patternType="darkGray"><fgColor rgb="FFFF0000"/><bgColor rgb="FF0000FF"/></patternFill>"#
        ),
        Some(0xBF_0040)
    );
    Ok(())
}

#[test]
fn an_unknown_pattern_is_black() -> Result<(), Box<dyn StdError>> {
    let workbook = read("theme")?;
    let fonts = font_colors().len();
    let fill = |fill: &str| colors(&workbook, fonts - 1 + fill_index(fill)).1;
    assert_eq!(
        fill(r#"<patternFill patternType="bogus"/>"#),
        Some(0x00_0000)
    );
    Ok(())
}

#[test]
fn a_pattern_without_a_type_has_no_background() -> Result<(), Box<dyn StdError>> {
    let workbook = read("theme")?;
    let fonts = font_colors().len();
    let fill = |fill: &str| colors(&workbook, fonts - 1 + fill_index(fill)).1;
    assert_eq!(
        fill(r#"<patternFill><fgColor rgb="FFFF0000"/></patternFill>"#),
        None
    );
    Ok(())
}

#[test]
fn a_gradient_mixes_the_colors_of_its_stops() -> Result<(), Box<dyn StdError>> {
    let workbook = read("theme")?;
    let fonts = font_colors().len();
    let fill = |fill: &str| colors(&workbook, fonts - 1 + fill_index(fill)).1;
    assert_eq!(
        fill(
            r#"<gradientFill type="path"><stop position="0"><color rgb="FFFF0000"/></stop><stop position="1"><color rgb="FF0000FF"/></stop></gradientFill>"#
        ),
        Some(0x7F_0080)
    );
    Ok(())
}

#[test]
fn the_font_and_fill_of_the_default_style_give_no_color_even_red_and_yellow()
-> Result<(), Box<dyn StdError>> {
    let workbook = read("bases")?;
    assert_eq!(colors(&workbook, 0), (None, None));
    Ok(())
}

#[test]
fn a_font_that_is_red_or_blue_gives_its_color_when_it_is_not_the_one_of_the_default_style()
-> Result<(), Box<dyn StdError>> {
    let workbook = read("bases")?;
    assert_eq!(colors(&workbook, 1).0, Some(0xFF_0000));
    assert_eq!(colors(&workbook, 2).0, Some(0x00_00FF));
    Ok(())
}

#[test]
fn the_first_font_that_is_not_the_one_of_the_base_is_red() -> Result<(), Box<dyn StdError>> {
    let workbook = read("bases")?;
    assert_eq!(colors(&workbook, 3).0, Some(0xFF_0000));
    assert_eq!(colors(&workbook, 4).0, Some(0x00_0000));
    Ok(())
}

#[test]
fn the_first_fill_that_is_not_the_one_of_the_base_is_yellow() -> Result<(), Box<dyn StdError>> {
    let workbook = read("bases")?;
    assert_eq!(colors(&workbook, 5).1, Some(0xFF_FF00));
    assert_eq!(colors(&workbook, 6).1, Some(0x00_FF00));
    Ok(())
}

#[test]
fn a_cell_without_a_style_has_no_font_color_whatever_the_first_xf_says()
-> Result<(), Box<dyn StdError>> {
    let workbook = read("first_xf_colored")?;
    assert_eq!(colors(&workbook, 0), (Some(0x00_00FF), Some(0x00_FF00)));
    let unstyled = CellPos { row: 29, col: 11 };
    assert_eq!(workbook.font_color_of(0, unstyled), None);
    Ok(())
}

#[test]
fn a_cell_without_a_style_has_no_background_whatever_the_first_xf_says()
-> Result<(), Box<dyn StdError>> {
    let workbook = read("first_xf_colored")?;
    assert_eq!(colors(&workbook, 0), (Some(0x00_00FF), Some(0x00_FF00)));
    let unstyled = CellPos { row: 29, col: 11 };
    assert_eq!(workbook.background_of(0, unstyled), None);
    Ok(())
}
