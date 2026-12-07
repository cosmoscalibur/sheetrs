//! The functions of the catalog that read or build references and the workbook around a cell.

use crate::fmath;
use sheetrs_core::{CellPos, ErrorKind, Value, Workbook};

use super::{Args, MANY, Operand, Run, error, number, string, text};
use crate::resolve::Resolved;

/// The number of arguments and the calculation of the function called `name`, when it is one of
/// these functions.
pub(super) fn find(name: &str) -> Option<(usize, usize, Run)> {
    Some(match name {
        "ADDRESS" => (2, 5, address),
        "AREAS" => (1, MANY, areas),
        "ERROR.TYPE" => (1, 1, |a| error_type(a, false)),
        "ERRORTYPE" => (1, 1, |a| error_type(a, true)),
        "SHEET" => (0, 1, sheet),
        "SHEETS" => (0, 1, sheets),
        "HYPERLINK" => (1, 2, hyperlink),
        "INDIRECT" => (1, 2, indirect),
        "STYLE" => (1, 3, style),
        "DDE" => (3, 4, dde),
        "GETPIVOTDATA" => (2, MANY, |_| error(ErrorKind::Ref)),
        "CELL" => (1, 2, cell),
        "INFO" => (1, 1, info),
        "CURRENT" => (0, 0, |_| error(ErrorKind::Other("Err:518".into()))),
        "COLOR" => (3, 4, color),
        "EUROCONVERT" => (3, 5, euro_convert),
        _ => return None,
    })
}

/// Whether a wrong number of arguments of the function called `name` is reported as `Err:504`.
pub(super) fn analysis(name: &str) -> bool {
    name == "HYPERLINK"
}

fn bad() -> Operand {
    error(ErrorKind::Other(super::EXTRA_ARGUMENT_IN_PAIR.into()))
}

fn invalid() -> Operand {
    error(ErrorKind::Other(super::INVALID_ARGUMENT.into()))
}

/// The letters of a column, from one.
fn letters(mut column: u32) -> String {
    let mut out = Vec::new();
    while column > 0 {
        column -= 1;
        out.push(char::from(b'A' + u8::try_from(column % 26).unwrap_or(0)));
        column /= 26;
    }
    out.iter().rev().collect()
}

/// A sheet name, quoted when it is not made of letters, digits and underscores or starts with a
/// digit.
fn quoted(name: &str) -> String {
    let plain = !name.is_empty()
        && !name.starts_with(|c: char| c.is_ascii_digit())
        && name.chars().all(|c| c.is_alphanumeric() || c == '_');
    if plain {
        name.to_owned()
    } else {
        format!("'{}'", name.replace('\'', "''"))
    }
}

fn address(args: &mut Args<'_, '_>) -> Operand {
    let (row, column) = match (args.number(0), args.number(1)) {
        (Ok(row), Ok(column)) => (row.trunc(), column.trunc()),
        (Err(kind), _) | (_, Err(kind)) => return error(kind),
    };
    let optional = |args: &mut Args<'_, '_>, at: usize, default: f64| {
        if at < args.len() && !args.missing[at] {
            args.number(at)
        } else {
            Ok(default)
        }
    };
    let (absolute, a1) = match (optional(args, 2, 1.0), optional(args, 3, 1.0)) {
        (Ok(absolute), Ok(a1)) => (absolute.trunc(), a1 != 0.0),
        (Err(kind), _) | (_, Err(kind)) => return error(kind),
    };
    if !(1.0..=1_048_576.0).contains(&row) || !(1.0..=16_384.0).contains(&column) {
        return invalid();
    }
    if absolute < 1.0 {
        return error(ErrorKind::Value);
    }
    let (row, column) = (super::whole(row), super::whole(column));
    let (row_absolute, column_absolute) = match super::whole(absolute) {
        2 => (true, false),
        3 => (false, true),
        4 => (false, false),
        _ => (true, true),
    };
    let prefix = if args.len() > 4 && !args.missing[4] {
        match text(args, 4) {
            Ok(name) if name.is_empty() => String::new(),
            Ok(name) => format!("{}{}", quoted(&name), if a1 { '.' } else { '!' }),
            Err(kind) => return error(kind),
        }
    } else {
        String::new()
    };
    let cell = if a1 {
        format!(
            "{}{}{}{}",
            if column_absolute { "$" } else { "" },
            letters(u32::try_from(column).unwrap_or(1)),
            if row_absolute { "$" } else { "" },
            row
        )
    } else {
        let part = |letter: char, value: usize, absolute: bool| {
            if absolute {
                format!("{letter}{value}")
            } else {
                format!("{letter}[{value}]")
            }
        };
        format!(
            "{}{}",
            part('R', row, row_absolute),
            part('C', column, column_absolute)
        )
    };
    string(format!("{prefix}{cell}"))
}

fn areas(args: &mut Args<'_, '_>) -> Operand {
    if args.len() > 1 {
        return bad();
    }
    match args.operand(0) {
        Operand::Area(_) => number(1.0),
        Operand::Areas(areas) => number(f64::from(u32::try_from(areas.len()).unwrap_or(u32::MAX))),
        Operand::Scalar(Value::Error(ErrorKind::Null)) => error(ErrorKind::Null),
        Operand::Scalar(_) | Operand::Array(_) => bad(),
    }
}

/// The number that the oracle gives an error: the one of its own, as `ERRORTYPE` returns it.
fn error_code(kind: &ErrorKind) -> Option<u32> {
    Some(match kind {
        ErrorKind::Null => 521,
        ErrorKind::DivZero => 532,
        ErrorKind::Value => 519,
        ErrorKind::Ref => 524,
        ErrorKind::Name => 525,
        ErrorKind::Num => 503,
        ErrorKind::Na => 32767,
        ErrorKind::Other(text) => text.strip_prefix("Err:")?.parse().ok()?,
    })
}

fn error_type(args: &mut Args<'_, '_>, own: bool) -> Operand {
    let Value::Error(kind) = args.scalar(0) else {
        return error(ErrorKind::Na);
    };
    let code = error_code(&kind);
    // A call with the wrong number of parameters is not calculated, so its error is the result.
    if matches!(code, Some(508 | 511)) {
        return error(kind);
    }
    let result = if own {
        code
    } else {
        match code {
            Some(521) => Some(1),
            Some(532) => Some(2),
            Some(519) => Some(3),
            Some(524) => Some(4),
            Some(525) => Some(5),
            Some(503) => Some(6),
            Some(32767) => Some(7),
            _ => None,
        }
    };
    result.map_or_else(|| error(ErrorKind::Na), |n| number(f64::from(n)))
}

fn sheet(args: &mut Args<'_, '_>) -> Operand {
    if args.len() == 0 {
        return number(f64::from(u32::try_from(args.site.sheet + 1).unwrap_or(0)));
    }
    match args.operand(0) {
        Operand::Area(area) => number(f64::from(u32::try_from(area.sheets.0 + 1).unwrap_or(0))),
        Operand::Areas(areas) => areas.first().map_or_else(bad, |area| {
            number(f64::from(u32::try_from(area.sheets.0 + 1).unwrap_or(0)))
        }),
        Operand::Scalar(Value::Text(name)) => {
            let wanted = name.to_lowercase();
            args.site
                .workbook
                .sheets()
                .position(|view| view.name().to_lowercase() == wanted)
                .map_or_else(invalid, |at| {
                    number(f64::from(u32::try_from(at + 1).unwrap_or(0)))
                })
        }
        Operand::Scalar(_) | Operand::Array(_) => bad(),
    }
}

fn sheets(args: &mut Args<'_, '_>) -> Operand {
    if args.len() == 0 {
        return number(f64::from(
            u32::try_from(args.site.workbook.sheets().len()).unwrap_or(0),
        ));
    }
    match args.operand(0) {
        Operand::Area(area) => number(f64::from(
            u32::try_from(area.sheets.1 - area.sheets.0 + 1).unwrap_or(0),
        )),
        Operand::Areas(areas) => areas.first().map_or_else(bad, |area| {
            number(f64::from(
                u32::try_from(area.sheets.1 - area.sheets.0 + 1).unwrap_or(0),
            ))
        }),
        Operand::Scalar(Value::Error(kind)) => error(kind),
        Operand::Scalar(_) | Operand::Array(_) => bad(),
    }
}

fn hyperlink(args: &mut Args<'_, '_>) -> Operand {
    let address = match text(args, 0) {
        Ok(address) => address,
        Err(kind) => return error(kind),
    };
    if args.len() > 1 {
        if args.missing[1] {
            return Operand::Scalar(Value::Number(0.0));
        }
        return args.operand(1);
    }
    string(address)
}

/// The cell that `reference`, written in A1 or in R1C1 from `from`, stands for.
fn parse_reference(reference: &str, a1: bool, from: (u32, u32), sheet: usize) -> Option<Resolved> {
    let (first, last) = reference
        .split_once(':')
        .map_or((reference, None), |(a, b)| (a, Some(b)));
    let part = |text: &str| -> Option<(Option<u32>, Option<u32>)> {
        if a1 {
            a1_part(text)
        } else {
            r1c1_part(text, from)
        }
    };
    let (row_a, column_a) = part(first)?;
    let (row_b, column_b) = match last {
        Some(text) => part(text)?,
        None if row_a.is_some() && column_a.is_some() => (row_a, column_a),
        None => return None,
    };
    let rows = match (row_a, row_b) {
        (Some(a), Some(b)) => (a.min(b), a.max(b)),
        (None, None) => (0, 1_048_575),
        _ => return None,
    };
    let columns = match (column_a, column_b) {
        (Some(a), Some(b)) => (a.min(b), a.max(b)),
        (None, None) => (0, 16_383),
        _ => return None,
    };
    Some(Resolved {
        sheets: (sheet, sheet),
        rows,
        columns,
    })
}

/// A cell, a column or a row in A1 notation: the row and the column from zero, either missing for
/// a whole column or row.
fn a1_part(text: &str) -> Option<(Option<u32>, Option<u32>)> {
    let text = text.replace('$', "");
    let letters_end = text
        .find(|c: char| !c.is_ascii_alphabetic())
        .unwrap_or(text.len());
    let (letters, digits) = text.split_at(letters_end);
    if digits.chars().any(|c| !c.is_ascii_digit()) || (letters.is_empty() && digits.is_empty()) {
        return None;
    }
    let column = if letters.is_empty() {
        None
    } else {
        let mut value = 0_u32;
        for c in letters.chars() {
            value = value * 26 + (u32::from(c.to_ascii_uppercase()) - u32::from('A') + 1);
            if value > 16_384 {
                return None;
            }
        }
        Some(value - 1)
    };
    let row = if digits.is_empty() {
        None
    } else {
        let value: u32 = digits.parse().ok()?;
        if !(1..=1_048_576).contains(&value) {
            return None;
        }
        Some(value - 1)
    };
    Some((row, column))
}

/// One coordinate of R1C1 notation, after its letter: from zero, relative to `origin` when it is
/// in brackets; `None` for the letter alone. Gives the rest of the text with it.
fn r1c1_coordinate(tail: &str, origin: u32) -> Option<(Option<u32>, &str)> {
    if let Some(bracket) = tail.strip_prefix('[') {
        let end = bracket.find(']')?;
        let offset: i64 = bracket[..end].parse().ok()?;
        let value = u32::try_from(i64::from(origin) + offset).ok()?;
        return Some((Some(value), &bracket[end + 1..]));
    }
    let digits_end = tail
        .find(|c: char| !c.is_ascii_digit())
        .unwrap_or(tail.len());
    if digits_end == 0 {
        return Some((None, tail));
    }
    let value: u32 = tail[..digits_end].parse().ok()?;
    Some((Some(value.checked_sub(1)?), &tail[digits_end..]))
}

/// A cell, a column or a row in R1C1 notation, relative to `from` with brackets.
fn r1c1_part(text: &str, from: (u32, u32)) -> Option<(Option<u32>, Option<u32>)> {
    let upper = text.to_ascii_uppercase();
    let mut rest = upper.as_str();
    let mut row = None;
    let mut column = None;
    let mut seen = false;
    if let Some(tail) = rest.strip_prefix('R') {
        let (value, after) = r1c1_coordinate(tail, from.0)?;
        (row, rest, seen) = (value, after, true);
    }
    if let Some(tail) = rest.strip_prefix('C') {
        let (value, after) = r1c1_coordinate(tail, from.1)?;
        (column, rest, seen) = (value, after, true);
    }
    if !rest.is_empty() || !seen {
        return None;
    }
    if row.is_some_and(|r| r >= 1_048_576) || column.is_some_and(|c| c >= 16_384) {
        return None;
    }
    Some((row, column))
}

fn indirect(args: &mut Args<'_, '_>) -> Operand {
    let reference = match args.scalar(0) {
        Value::Text(text) => text.to_string(),
        Value::Error(kind) => return error(kind),
        _ => return error(ErrorKind::Ref),
    };
    let a1 = if args.len() > 1 && !args.missing[1] {
        match args.number(1) {
            Ok(flag) => flag != 0.0,
            Err(kind) => return error(kind),
        }
    } else {
        true
    };
    let (name, body) = match reference.rfind(['!', '.']) {
        Some(at) if !reference[..at].is_empty() || reference.contains('!') => (
            Some(reference[..at].trim_matches('\'').replace("''", "'")),
            &reference[at + 1..],
        ),
        _ => (None, reference.as_str()),
    };
    let names_a_sheet = name.is_some();
    let sheet = match name {
        None => args.site.sheet,
        Some(name) => {
            let wanted = name.to_lowercase();
            match args
                .site
                .workbook
                .sheets()
                .position(|view| view.name().to_lowercase() == wanted)
            {
                Some(at) => at,
                None => return error(ErrorKind::Ref),
            }
        }
    };
    let from = (args.site.cell.row, args.site.cell.col);
    if let Some(area) = parse_reference(body, a1, from, sheet) {
        return Operand::Area(area);
    }
    // A text that is no reference may name a defined name, which gives what the name stands for;
    // one that is not defined is a reference that is not there.
    if !names_a_sheet && a1 {
        let named = crate::eval::name(&reference, args.site, &mut crate::eval::Frame::default());
        if !matches!(&named, Operand::Scalar(Value::Error(ErrorKind::Name))) {
            return named;
        }
    }
    error(ErrorKind::Ref)
}

fn style(args: &mut Args<'_, '_>) -> Operand {
    for at in 1..args.len().min(2) {
        if !args.missing[at] && matches!(args.scalar(at), Value::Text(_)) {
            return error(ErrorKind::Value);
        }
    }
    number(0.0)
}

fn dde(args: &mut Args<'_, '_>) -> Operand {
    if args.len() > 3 && !args.missing[3] {
        match args.number(3) {
            Ok(_) => {}
            Err(kind) => return error(kind),
        }
    }
    error(ErrorKind::Na)
}

/// The first cell of the reference at `at`, or the cell of the formula when the argument is left
/// out: the sheet, the row and the column.
fn target(args: &mut Args<'_, '_>, at: usize) -> Result<(usize, u32, u32), ErrorKind> {
    if at >= args.len() {
        let here = args.site.cell;
        return Ok((args.site.sheet, here.row, here.col));
    }
    match args.operand(at) {
        Operand::Area(area) => Ok((area.sheets.0, area.rows.0, area.columns.0)),
        Operand::Areas(areas) => areas
            .first()
            .map(|area| (area.sheets.0, area.rows.0, area.columns.0))
            .ok_or(ErrorKind::Ref),
        Operand::Scalar(Value::Error(kind)) => Err(kind),
        Operand::Scalar(_) | Operand::Array(_) => Err(ErrorKind::Ref),
    }
}

fn cell(args: &mut Args<'_, '_>) -> Operand {
    let kind = match text(args, 0) {
        Ok(kind) => kind.to_lowercase(),
        Err(error_kind) => return error(error_kind),
    };
    let (sheet, row, column) = match target(args, 1) {
        Ok(place) => place,
        Err(kind) => return error(kind),
    };
    let (row_number, column_number) = (row + 1, column + 1);
    let value = || args.site.cell_value(sheet, row, column);
    let formula = || args.site.holds_formula(sheet, row, column);
    let described = || {
        crate::cell_format::describe(
            args.site
                .workbook
                .number_format_of(sheet, CellPos { row, col: column }),
        )
    };
    match kind.as_str() {
        "address" => {
            let own = sheet == args.site.sheet;
            let name = args
                .site
                .workbook
                .sheets()
                .nth(sheet)
                .map(|view| quoted(view.name()))
                .unwrap_or_default();
            string(format!(
                "{}${}${}",
                if own {
                    String::new()
                } else {
                    format!("${name}.")
                },
                letters(column_number),
                row_number
            ))
        }
        "filename" => {
            let name = args
                .site
                .workbook
                .sheets()
                .nth(sheet)
                .map(|view| view.name().to_owned())
                .unwrap_or_default();
            string(format!(
                "'{}'#${name}",
                args.site
                    .workbook
                    .environment()
                    .document_url
                    .as_deref()
                    .unwrap_or_default()
            ))
        }
        "col" => number(f64::from(column_number)),
        "row" => number(f64::from(row_number)),
        "sheet" => number(f64::from(u32::try_from(sheet + 1).unwrap_or(0))),
        "contents" => {
            if sheet == args.site.sheet && row == args.site.cell.row && column == args.site.cell.col
            {
                error(ErrorKind::Other("Err:522".into()))
            } else {
                Operand::Scalar(value())
            }
        }
        "type" => string(
            match value() {
                Value::Empty => "b",
                Value::Text(_) if !formula() => "l",
                _ => "v",
            }
            .to_owned(),
        ),
        "prefix" => string(
            if matches!(value(), Value::Text(_)) && !formula() {
                "'"
            } else {
                "\u{0}"
            }
            .to_owned(),
        ),
        "color" => number(f64::from(u8::from(described().negative_color))),
        "parentheses" => number(f64::from(u8::from(described().parentheses))),
        "protect" => number(1.0),
        "width" => number(measure_column_width(args.site.workbook, sheet, column)),
        "format" => string(described().format),
        "coord" => string(format!(
            "${}:${}${}",
            letters(u32::try_from(sheet + 1).unwrap_or(1)),
            letters(column_number),
            row_number
        )),
        _ => invalid(),
    }
}

/// What `CELL("width")` gives for the column at `column` of the sheet at `sheet`: 0 for a hidden
/// column, else its width in whole twips (a width in digits counts with
/// [`Workbook::digit_twips`]) divided by the digit of the font of the default cell style
/// ([`Workbook::cell_style_digit_twips`]) and rounded down. A column without a width of its own has the
/// default width of its sheet ([`sheetrs_core::SheetView::column_width_at`]).
fn measure_column_width(workbook: &Workbook, sheet: usize, column: u32) -> f64 {
    let Some(view) = workbook.sheets().nth(sheet) else {
        return 0.0;
    };
    if view
        .column_attrs_at(column)
        .is_some_and(|attrs| attrs.visibility.is_hidden())
    {
        return 0.0;
    }
    (view
        .column_width_at(column)
        .in_points_with(workbook.digit_twips())
        * 20.0)
        .round()
        .div_euclid(workbook.cell_style_digit_twips())
}

fn info(args: &mut Args<'_, '_>) -> Operand {
    let kind = match text(args, 0) {
        Ok(kind) => kind.to_lowercase(),
        Err(error_kind) => return error(error_kind),
    };
    match kind.as_str() {
        "recalc" => string("Automatic".to_owned()),
        "numfile" => number(1.0),
        "system" => string(
            args.site
                .workbook
                .environment()
                .system
                .clone()
                .unwrap_or_else(|| "LINUX".to_owned()),
        ),
        "osversion" => string(
            args.site
                .workbook
                .environment()
                .os_version
                .clone()
                .unwrap_or_else(|| "linux".to_owned()),
        ),
        "release" => string(
            args.site
                .workbook
                .environment()
                .release
                .clone()
                .unwrap_or_else(|| env!("CARGO_PKG_VERSION").to_owned()),
        ),
        "directory" => args
            .site
            .workbook
            .environment()
            .directory
            .clone()
            .map_or_else(|| error(ErrorKind::Na), string),
        "origin" | "memavail" | "memused" | "totmem" => error(ErrorKind::Na),
        _ => invalid(),
    }
}

fn color(args: &mut Args<'_, '_>) -> Operand {
    let mut parts = Vec::with_capacity(args.len());
    for at in 0..args.len() {
        match args.number(at) {
            Ok(n) if (0.0..256.0).contains(&n) => parts.push(super::whole(n)),
            Ok(_) => return invalid(),
            Err(kind) => return error(kind),
        }
    }
    let alpha = parts.get(3).copied().unwrap_or(0);
    number(f64::from(
        u32::try_from((alpha << 24) | (parts[0] << 16) | (parts[1] << 8) | parts[2]).unwrap_or(0),
    ))
}

/// The fixed rate of a currency of the euro: how many it takes for one euro, and the decimals of
/// its amounts.
fn currency(code: &str) -> Option<(f64, i32)> {
    Some(match code.to_uppercase().as_str() {
        "EUR" => (1.0, 2),
        "DEM" | "BGN" => (1.95583, 2),
        "FRF" => (6.55957, 2),
        "ATS" => (13.7603, 2),
        "ITL" => (1936.27, 0),
        "BEF" | "LUF" => (40.3399, 0),
        "FIM" => (5.94573, 2),
        "IEP" => (0.787_564, 2),
        "PTE" => (200.482, 2),
        "ESP" => (166.386, 0),
        "GRD" => (340.750, 2),
        "NLG" => (2.20371, 2),
        "SIT" => (239.640, 2),
        "CYP" => (0.585_274, 2),
        "MTL" => (0.4293, 2),
        "SKK" => (30.1260, 2),
        "EEK" => (15.6466, 2),
        "LVL" => (0.702_804, 2),
        "LTL" => (3.4528, 2),
        "HRK" => (7.5345, 2),
        _ => return None,
    })
}

fn euro_convert(args: &mut Args<'_, '_>) -> Operand {
    let amount = match args.number(0) {
        Ok(amount) => amount,
        Err(kind) => return error(kind),
    };
    let (from, to) = match (text(args, 1), text(args, 2)) {
        (Ok(from), Ok(to)) => (from, to),
        (Err(kind), _) | (_, Err(kind)) => return error(kind),
    };
    let optional = |args: &mut Args<'_, '_>, at: usize| {
        if at < args.len() && !args.missing[at] {
            args.number(at).map(Some)
        } else {
            Ok(None)
        }
    };
    let (full, triangulation) = match (optional(args, 3), optional(args, 4)) {
        (Ok(full), Ok(triangulation)) => (full.is_some_and(|f| f != 0.0), triangulation),
        (Err(kind), _) | (_, Err(kind)) => return error(kind),
    };
    let (Some((rate_from, _)), Some((rate_to, decimals))) = (currency(&from), currency(&to)) else {
        return invalid();
    };
    if let Some(digits) = triangulation
        && digits < 3.0
    {
        return invalid();
    }
    let round = |value: f64, digits: i32| {
        let scale = fmath::powi(10_f64, digits);
        (value * scale).abs().round().copysign(value) / scale
    };
    let mut result = if from.eq_ignore_ascii_case(&to) {
        amount
    } else if from.eq_ignore_ascii_case("EUR") {
        amount * rate_to
    } else if to.eq_ignore_ascii_case("EUR") {
        amount / rate_from
    } else {
        let euros = amount / rate_from;
        let euros = triangulation.map_or(euros, |digits| {
            round(
                euros,
                i32::try_from(super::whole(digits.trunc())).unwrap_or(i32::MAX),
            )
        });
        euros * rate_to
    };
    if !full {
        result = round(result, decimals);
    }
    number(result)
}
