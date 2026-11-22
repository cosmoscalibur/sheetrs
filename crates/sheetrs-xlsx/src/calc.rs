//! The `calcPr` element of the workbook part: what the format keeps of the settings of the
//! calculation. Case, whole-cell matching and the search mode have no field in it; `LibreOffice`
//! reads every XLSX with the settings of [`Settings::xlsx_absent`].

use std::fmt::Write as _;

use quick_xml::events::BytesStart;
use sheetrs_core::Settings;

use crate::Error;
use crate::lexical;
use crate::xml::attribute;

const PREFIX: &str = "calcPr@";
/// The attributes that are read into a setting; any other is kept as it is.
const MODELLED: &[&str] = &["iterate", "iterateCount", "iterateDelta", "fullPrecision"];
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
    if let Some(steps) =
        attribute(element, "iterateCount", part)?.and_then(|text| text.trim().parse::<u32>().ok())
    {
        settings.iteration.steps = steps;
    }
    if let Some(change) = attribute(element, "iterateDelta", part)?
        .and_then(|text| text.trim().parse::<f64>().ok())
        .filter(|change| change.is_finite())
    {
        settings.iteration.minimum_change = change;
    }
    if let Some(text) = attribute(element, "fullPrecision", part)? {
        settings.precision_as_shown = !lexical::workbook_flag(&text);
    }
    let mut attributes = element.attributes();
    attributes.with_checks(false);
    for found in attributes.flatten() {
        let local = found.key.local_name();
        let name = local.as_ref().to_owned();
        if !MODELLED.contains(&name.as_str()) {
            let value = found.value.as_ref();
            settings.set_opaque(&format!("{PREFIX}{name}"), value);
        }
    }
    Ok(())
}

/// The `calcPr` element of `settings`.
pub(crate) fn element(settings: &Settings) -> String {
    let iteration = settings.iteration;
    let mut text = format!(
        r#"<calcPr iterateCount="{}" iterate="{}" iterateDelta="{}""#,
        iteration.steps, iteration.enabled, iteration.minimum_change
    );
    if settings.precision_as_shown {
        text.push_str(r#" fullPrecision="false""#);
    }
    for (key, value) in &settings.opaque {
        if let Some(name) = key.strip_prefix(PREFIX) {
            let _ = write!(text, r#" {name}="{}""#, value.replace('"', "&quot;"));
        }
    }
    text.push_str("/>");
    text
}

/// `tail` without its `calcPr` element.
pub(crate) fn without_element(tail: &str) -> String {
    let Some(start) = tail.find("<calcPr") else {
        return tail.to_owned();
    };
    let end = tail
        .get(start..)
        .and_then(|rest| rest.find("/>"))
        .map(|at| start + at + 2);
    match end {
        Some(end) => format!(
            "{}{}",
            tail.get(..start).unwrap_or_default(),
            tail.get(end..).unwrap_or_default()
        ),
        None => tail.to_owned(),
    }
}

/// Whether the `calcPr` element of `tail` says what `settings` say, so that it is kept as it was
/// written; a tail without the element says what a workbook without it says.
pub(crate) fn unchanged(tail: &str, settings: &Settings) -> bool {
    let mut found = Settings::xlsx_absent();
    if let Some(start) = tail.find("<calcPr")
        && let Some(length) = tail.get(start..).and_then(|rest| rest.find("/>"))
    {
        let snippet = &tail[start..start + length + 2];
        let mut reader = quick_xml::Reader::from_str(snippet);
        if let Ok(quick_xml::events::Event::Empty(element)) = reader.read_event()
            && read(&element, &mut found, "calcPr").is_err()
        {
            return false;
        }
    } else {
        return false;
    }
    found.iteration == settings.iteration
        && found.precision_as_shown == settings.precision_as_shown
        && found.opaque == settings.opaque
}
