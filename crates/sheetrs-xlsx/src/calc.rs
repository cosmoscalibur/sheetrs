//! The `calcPr` element of the workbook part: what the format keeps of the settings of the
//! calculation. Case, whole-cell matching and the search mode have no field in it; `LibreOffice`
//! reads every XLSX with the settings of [`Settings::xlsx_absent`].

use std::fmt::Write as _;

use quick_xml::events::{BytesStart, Event};
use sheetrs_core::{CalculationMode, Iteration, Settings};

use crate::Error;
use crate::lexical;
use crate::xml::attribute;

const PREFIX: &str = "calcPr@";
/// The attributes that are read into a setting; any other is kept as it is.
const MODELLED: &[&str] = &[
    "iterate",
    "iterateCount",
    "iterateDelta",
    "fullPrecision",
    "calcMode",
];
/// The change under which an iteration stops when the element exists and says nothing, which
/// differs from that of a workbook without the element.
const ELEMENT_DELTA: f64 = 0.0001;

/// Reads a `calcPr` element into `settings`.
pub(crate) fn read(
    element: &BytesStart<'_>,
    settings: &mut Settings,
    part: &str,
) -> Result<(), Error> {
    settings.iteration.minimum_change = ELEMENT_DELTA;
    if let Some(text) = attribute(element, "iterate", part)? {
        settings.iteration.enabled = lexical::workbook_flag(&text);
    }
    if let Some(text) = attribute(element, "iterateCount", part)? {
        settings.iteration.steps = Iteration::steps_from_text(&text);
    }
    if let Some(text) = attribute(element, "iterateDelta", part)? {
        settings.iteration.minimum_change = Iteration::change_from_text(&text);
    }
    if let Some(text) = attribute(element, "fullPrecision", part)? {
        settings.precision_as_shown = !lexical::workbook_flag(&text);
    }
    if let Some(text) = attribute(element, "calcMode", part)? {
        // `LibreOffice` calculates by hand whatever is neither of the automatic modes.
        settings.calculation = match text.as_str() {
            "auto" => CalculationMode::Automatic,
            "autoNoTable" => CalculationMode::AutomaticExceptTables,
            _ => CalculationMode::Manual,
        };
    }
    let mut attributes = element.attributes();
    attributes.with_checks(false);
    for found in attributes.flatten() {
        let local = found.key.local_name();
        let name = local.as_ref().to_owned();
        if !MODELLED.contains(&name.as_str()) {
            let value = quick_xml::escape::unescape(&found.value)
                .map_or_else(|_| found.value.to_string(), std::borrow::Cow::into_owned);
            settings.set_opaque(&format!("{PREFIX}{name}"), &value);
        }
    }
    Ok(())
}

/// The `calcPr` element of `settings`.
pub(crate) fn element(settings: &Settings) -> String {
    let iteration = settings.iteration;
    let mut text = format!(
        r#"<calcPr iterateCount="{}" iterate="{}" iterateDelta="{}""#,
        iteration.steps,
        iteration.enabled,
        Iteration::change_to_text(iteration.minimum_change)
    );
    if settings.precision_as_shown {
        text.push_str(r#" fullPrecision="false""#);
    }
    match settings.calculation {
        CalculationMode::Automatic => {}
        CalculationMode::AutomaticExceptTables => text.push_str(r#" calcMode="autoNoTable""#),
        CalculationMode::Manual => text.push_str(r#" calcMode="manual""#),
    }
    for (key, value) in &settings.opaque {
        if let Some(name) = key.strip_prefix(PREFIX) {
            let _ = write!(text, r#" {name}="{}""#, quick_xml::escape::escape(value));
        }
    }
    text.push_str("/>");
    text
}

/// The byte range of the `calcPr` element of `tail`, self-closed or with its end tag, and the
/// element read from its start tag.
fn locate(tail: &str) -> Option<(usize, usize, BytesStart<'static>)> {
    let mut from = 0;
    let start = loop {
        let at = from + tail.get(from..)?.find("<calcPr")?;
        let next = tail.as_bytes().get(at + "<calcPr".len())?;
        if next.is_ascii_whitespace() || matches!(next, b'/' | b'>') {
            break at;
        }
        from = at + 1;
    };
    let mut reader = quick_xml::Reader::from_str(tail.get(start..)?);
    let element = match reader.read_event().ok()? {
        Event::Empty(element) => element.into_owned(),
        Event::Start(element) => {
            let owned = element.into_owned();
            reader.read_to_end(owned.name()).ok()?;
            owned
        }
        _ => return None,
    };
    let end = start + usize::try_from(reader.buffer_position()).ok()?;
    Some((start, end, element))
}

/// `tail` without its `calcPr` element, whether it is self-closed or has an end tag.
pub(crate) fn without_element(tail: &str) -> String {
    let Some((start, end, _)) = locate(tail) else {
        return tail.to_owned();
    };
    format!(
        "{}{}",
        tail.get(..start).unwrap_or_default(),
        tail.get(end..).unwrap_or_default()
    )
}

/// Whether the `calcPr` element of `tail` says what `settings` say, so that it is kept as it was
/// written; a tail without the element says what a workbook without it says.
pub(crate) fn unchanged(tail: &str, settings: &Settings) -> bool {
    let mut found = Settings::xlsx_absent();
    let Some((_, _, element)) = locate(tail) else {
        return false;
    };
    if read(&element, &mut found, "calcPr").is_err() {
        return false;
    }
    found.iteration == settings.iteration
        && found.precision_as_shown == settings.precision_as_shown
        && found.calculation == settings.calculation
        && found.opaque == settings.opaque
}
