//! The `table:calculation-settings` of a document: what the format keeps of the settings of the
//! calculation, read into [`Settings`] and written back from it.

use sheetrs_core::{Iteration, LabelLookup, SearchMode, Settings};

const PREFIX: &str = "calculation-settings@";
const KEYS: &[&str] = &["null-year"];

fn attribute<'a>(attrs: &'a [(String, String)], name: &str) -> Option<&'a str> {
    attrs
        .iter()
        .find(|(key, _)| key == name)
        .map(|(_, value)| value.as_str())
}

/// `text` as the value of an attribute delimited by double quotes.
fn escape_attribute(text: &str) -> String {
    let mut escaped = String::with_capacity(text.len());
    for character in text.chars() {
        match character {
            '&' => escaped.push_str("&amp;"),
            '<' => escaped.push_str("&lt;"),
            '>' => escaped.push_str("&gt;"),
            '"' => escaped.push_str("&quot;"),
            '\t' => escaped.push_str("&#9;"),
            '\n' => escaped.push_str("&#10;"),
            '\r' => escaped.push_str("&#13;"),
            other => escaped.push(other),
        }
    }
    escaped
}

fn flag(text: &str) -> bool {
    text == "true"
}

/// Applies the attributes of a `table:calculation-settings` to `settings`.
pub(crate) fn read_settings(settings: &mut Settings, attrs: &[(String, String)]) {
    if let Some(text) = attribute(attrs, "case-sensitive") {
        settings.case_sensitive = flag(text);
    }
    if let Some(text) = attribute(attrs, "precision-as-shown") {
        settings.precision_as_shown = flag(text);
    }
    if let Some(text) = attribute(attrs, "automatic-find-labels") {
        settings.label_lookup = if flag(text) {
            LabelLookup::Automatic
        } else {
            LabelLookup::Off
        };
    }
    if let Some(text) = attribute(attrs, "search-criteria-must-apply-to-whole-cell") {
        settings.whole_cell = flag(text);
    }
    // Wildcards win; with none the patterns are regular expressions, unless the document says
    // they are not.
    let wildcards = attribute(attrs, "use-wildcards").is_some_and(flag);
    let regex = attribute(attrs, "use-regular-expressions").is_none_or(flag);
    settings.search = if wildcards {
        SearchMode::Wildcards
    } else if regex {
        SearchMode::Regex
    } else {
        SearchMode::Literal
    };
    for key in KEYS {
        if let Some(text) = attribute(attrs, key) {
            settings.set_opaque(&format!("{PREFIX}{key}"), text);
        }
    }
}

/// Applies the attributes of a `table:iteration` to `settings`.
pub(crate) fn read_iteration(settings: &mut Settings, attrs: &[(String, String)]) {
    settings.iteration.enabled = attribute(attrs, "status") == Some("enable");
    if let Some(text) = attribute(attrs, "steps") {
        settings.iteration.steps = Iteration::steps_from_text(text);
    }
    if let Some(text) = attribute(attrs, "maximum-difference") {
        settings.iteration.minimum_change = Iteration::change_from_text(text);
    }
}

/// The attributes and the children of a `table:calculation-settings` that say what differs from
/// a document that says nothing, which `LibreOffice` reads as a new document: only what differs
/// is written, with the null date `date` when it is not the default one.
pub(crate) fn element(settings: &Settings, null_date: Option<&str>) -> String {
    let mut attributes = String::new();
    let defaults = Settings::default();
    if !settings.case_sensitive {
        attributes.push_str(r#" table:case-sensitive="false""#);
    }
    if settings.precision_as_shown {
        attributes.push_str(r#" table:precision-as-shown="true""#);
    }
    if !settings.whole_cell {
        attributes.push_str(r#" table:search-criteria-must-apply-to-whole-cell="false""#);
    }
    if settings.label_lookup == LabelLookup::Off {
        attributes.push_str(r#" table:automatic-find-labels="false""#);
    }
    // A document that says nothing about the patterns has regular expressions, so the three
    // modes are written out.
    let (wildcards, regex) = match settings.search {
        SearchMode::Wildcards => ("true", "false"),
        SearchMode::Regex => ("false", "true"),
        SearchMode::Literal => ("false", "false"),
    };
    let _ = std::fmt::write(
        &mut attributes,
        format_args!(
            r#" table:use-regular-expressions="{regex}" table:use-wildcards="{wildcards}""#
        ),
    );
    for key in KEYS {
        if let Some(text) = settings.opaque_value(&format!("{PREFIX}{key}")) {
            let _ = std::fmt::write(
                &mut attributes,
                format_args!(r#" table:{key}="{}""#, escape_attribute(text)),
            );
        }
    }
    let mut children = String::new();
    if let Some(date) = null_date {
        let _ = std::fmt::write(
            &mut children,
            format_args!(r#"<table:null-date table:date-type="date" table:date-value="{date}"/>"#),
        );
    }
    let iteration = settings.iteration;
    if iteration.enabled
        || iteration.steps != defaults.iteration.steps
        || iteration.minimum_change.to_bits() != defaults.iteration.minimum_change.to_bits()
    {
        let status = if iteration.enabled {
            "enable"
        } else {
            "disable"
        };
        let _ = std::fmt::write(
            &mut children,
            format_args!(
                r#"<table:iteration table:status="{status}" table:steps="{}" table:maximum-difference="{}"/>"#,
                iteration.steps,
                Iteration::change_to_text(iteration.minimum_change)
            ),
        );
    }
    format!("<table:calculation-settings{attributes}>{children}</table:calculation-settings>")
}
