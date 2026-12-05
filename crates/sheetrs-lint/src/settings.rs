//! The file of settings of the linter: which rules run, the least serious severity that is reported and the
//! parameters of the rules. The format is described in `docs/specs/lint/settings.md`.

use std::collections::HashSet;
use std::fmt;

use sheetrs_core::DateSystem;
use toml_edit::{Document, Item, TableLike};

use crate::{Config, RuleId, Severity, Steps, rules};

/// The namespaces of the identifiers of the rules, which select every rule that they hold.
pub(crate) const NAMESPACES: [&str; 3] = ["perfectxl", "excelint", "sheetrs"];

/// The keys of `[parameters]`, the fields of [`Config`].
const PARAMETERS: [&str; 14] = [
    "max_sheets",
    "avoid_sheet_names",
    "max_if_nesting",
    "nested_calls",
    "operations",
    "references",
    "formula_length",
    "max_text_length",
    "pii_identity_headers",
    "pii_personal_headers",
    "today",
    "excelint_most_fixes",
    "excelint_share",
    "max_sheet_refs",
];

/// Which rules run, what they report and with which parameters.
#[derive(Debug, Clone, PartialEq)]
pub struct Settings {
    /// The parameters of the rules.
    pub config: Config,
    /// The selectors of the rules that run, each an identifier or a namespace; every rule when it is `None`.
    pub select: Option<Vec<String>>,
    /// The selectors of the rules that do not run, which win over `select`.
    pub ignore: Vec<String>,
    /// The least serious severity that is reported.
    pub severity: Severity,
}

impl Default for Settings {
    fn default() -> Self {
        Self {
            config: Config::default(),
            select: None,
            ignore: Vec::new(),
            severity: Severity::Observation,
        }
    }
}

/// What is wrong with the settings, as the text to print.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct SettingsError(String);

impl fmt::Display for SettingsError {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter.write_str(&self.0)
    }
}

impl std::error::Error for SettingsError {}

impl Settings {
    /// The settings that a file in TOML writes; what it does not write keeps its default.
    ///
    /// # Errors
    ///
    /// A text that is not TOML, a key that is not one of the settings or of the parameters, a value of the wrong
    /// type or out of range, and a selector that names no rule, each with its line.
    pub fn from_toml(text: &str) -> Result<Self, SettingsError> {
        let document = Document::parse(text).map_err(|error| SettingsError(error.to_string()))?;
        let at = |span: Option<std::ops::Range<usize>>, message: String| {
            let line = span.map_or(0, |span| text[..span.start].matches('\n').count() + 1);
            SettingsError(if line == 0 {
                message
            } else {
                format!("line {line}: {message}")
            })
        };
        let mut settings = Self::default();
        for (key, item) in document.as_table() {
            let error = |message: String| at(item.span(), message);
            match key {
                "select" => settings.select = Some(strings(item, key).map_err(error)?),
                "ignore" => settings.ignore = strings(item, key).map_err(error)?,
                "severity" => {
                    settings.severity =
                        item.as_str().and_then(Severity::of_name).ok_or_else(|| {
                            error(format!("{key} is one of risk, weakness or observation"))
                        })?;
                }
                "parameters" => {
                    let table = item
                        .as_table_like()
                        .ok_or_else(|| error(format!("{key} is a table")))?;
                    read_parameters(table, &mut settings.config, &at)?;
                }
                _ => {
                    return Err(error(format!(
                        "{key} is not a setting; the settings are select, ignore, severity and parameters"
                    )));
                }
            }
        }
        settings
            .select_rules()
            .map_err(|(list, SettingsError(message))| {
                at(document.as_table().get(list).and_then(Item::span), message)
            })?;
        Ok(settings)
    }

    /// The identifiers of the rules that run: those that `select` names, or every one, less those that `ignore`
    /// names.
    ///
    /// # Errors
    ///
    /// A selector that names no rule.
    pub fn selected(&self) -> Result<HashSet<RuleId>, SettingsError> {
        self.select_rules().map_err(|(_, error)| error)
    }

    /// [`Settings::selected`], with the list (`select` or `ignore`) of a selector that names no rule.
    fn select_rules(&self) -> Result<HashSet<RuleId>, (&'static str, SettingsError)> {
        let ids = rules::ids();
        let matching = |list: &'static str,
                        selector: &str|
         -> Result<Vec<RuleId>, (&'static str, SettingsError)> {
            let namespace = selector.strip_suffix('/').unwrap_or(selector);
            let found: Vec<RuleId> = ids
                .iter()
                .copied()
                .filter(|id| {
                    *id == selector
                        || (NAMESPACES.contains(&namespace)
                            && id
                                .strip_prefix(namespace)
                                .is_some_and(|rest| rest.starts_with('/')))
                })
                .collect();
            if found.is_empty() {
                Err((
                    list,
                    SettingsError(format!(
                        "{selector} in {list} names no rule; a selector is the identifier of a rule \
                         (perfectxl/double-count) or a namespace ({})",
                        NAMESPACES.join(", ")
                    )),
                ))
            } else {
                Ok(found)
            }
        };
        let mut selected: HashSet<RuleId> = match &self.select {
            None => ids.iter().copied().collect(),
            Some(selectors) => {
                let mut selected = HashSet::new();
                for selector in selectors {
                    selected.extend(matching("select", selector)?);
                }
                selected
            }
        };
        for selector in &self.ignore {
            for id in matching("ignore", selector)? {
                selected.remove(id);
            }
        }
        Ok(selected)
    }
}

/// A list of strings.
fn strings(item: &Item, key: &str) -> Result<Vec<String>, String> {
    item.as_array()
        .and_then(|array| {
            array
                .iter()
                .map(|value| value.as_str().map(str::to_owned))
                .collect()
        })
        .ok_or_else(|| format!("{key} is a list of strings"))
}

/// Reads the parameters of `table` into `config`.
fn read_parameters(
    table: &dyn TableLike,
    config: &mut Config,
    at: &impl Fn(Option<std::ops::Range<usize>>, String) -> SettingsError,
) -> Result<(), SettingsError> {
    for (key, item) in table.iter() {
        let error = |message: String| at(item.span(), message);
        let count = || -> Result<usize, SettingsError> {
            item.as_integer()
                .and_then(|number| usize::try_from(number).ok())
                .ok_or_else(|| error(format!("{key} is a whole number of zero or more")))
        };
        match key {
            "max_sheets" => config.max_sheets = count()?,
            "max_if_nesting" => config.max_if_nesting = count()?,
            "formula_length" => config.formula_length = count()?,
            "max_text_length" => config.max_text_length = count()?,
            "excelint_most_fixes" => config.excelint_most_fixes = count()?,
            "max_sheet_refs" => config.max_sheet_refs = count()?,
            "avoid_sheet_names" => config.avoid_sheet_names = strings(item, key).map_err(error)?,
            "pii_identity_headers" => {
                config.pii_identity_headers = strings(item, key).map_err(error)?;
            }
            "pii_personal_headers" => {
                config.pii_personal_headers = strings(item, key).map_err(error)?;
            }
            "nested_calls" => {
                config.nested_calls = steps(item, key, config.nested_calls).map_err(error)?;
            }
            "operations" => {
                config.operations = steps(item, key, config.operations).map_err(error)?;
            }
            "references" => {
                config.references = steps(item, key, config.references).map_err(error)?;
            }
            "excelint_share" => {
                config.excelint_share = item
                    .as_float()
                    .or_else(|| {
                        item.as_integer()
                            .and_then(|number| i32::try_from(number).ok())
                            .map(f64::from)
                    })
                    .filter(|share| (0.0..=1.0).contains(share))
                    .ok_or_else(|| error(format!("{key} is a number from 0 to 1")))?;
            }
            "today" => {
                let date = item
                    .as_datetime()
                    .filter(|moment| moment.time.is_none() && moment.offset.is_none())
                    .and_then(|moment| moment.date);
                let today = match (item.as_str(), item.as_integer(), item.as_float()) {
                    _ if date.is_some() => date
                        .and_then(|date| {
                            DateSystem::Date1900.serial_of_date(
                                i64::from(date.year),
                                u32::from(date.month),
                                u32::from(date.day),
                            )
                        })
                        .and_then(|serial| i32::try_from(serial).ok())
                        .map(f64::from)
                        .ok_or_else(String::new),
                    (Some(text), _, _) => parse_today(text),
                    (_, Some(number), _) => i32::try_from(number)
                        .map(f64::from)
                        .map_err(|_| String::new()),
                    (_, _, Some(number)) => Ok(number),
                    _ => Err(String::new()),
                };
                config.today = Some(today.map_err(|_| {
                    error(format!(
                        "{key} is a date such as \"2026-12-04\" or a serial number"
                    ))
                })?);
            }
            _ => {
                return Err(error(format!(
                    "{key} is not a parameter; the parameters are {}",
                    PARAMETERS.join(", ")
                )));
            }
        }
    }
    Ok(())
}

/// The steps of a table `{ weakness = 5, risk = 7 }`; a step that it does not write keeps the one of `steps`.
fn steps(item: &Item, key: &str, mut steps: Steps) -> Result<Steps, String> {
    let message =
        || format!("{key} is a table {{ weakness = N, risk = M }} with weakness at most risk");
    let table = item.as_table_like().ok_or_else(message)?;
    for (name, value) in table.iter() {
        let number = value
            .as_integer()
            .and_then(|number| usize::try_from(number).ok())
            .ok_or_else(message)?;
        match name {
            "weakness" => steps.weakness = number,
            "risk" => steps.risk = number,
            _ => return Err(message()),
        }
    }
    if steps.weakness > steps.risk {
        return Err(message());
    }
    Ok(steps)
}

/// The day of `text` as a serial number of the 1900 date system: a number, or a date written `YYYY-MM-DD`.
///
/// # Errors
///
/// A text that is neither, or a date that does not exist.
pub fn parse_today(text: &str) -> Result<f64, String> {
    let message = || format!("{text} is not a date such as 2026-12-04 or a serial number");
    if let Ok(serial) = text.parse::<f64>() {
        return serial.is_finite().then_some(serial).ok_or_else(message);
    }
    let mut parts = text.split('-');
    let mut part = |digits: usize| -> Option<u32> {
        parts
            .next()
            .filter(|part| part.len() == digits && part.bytes().all(|byte| byte.is_ascii_digit()))?
            .parse()
            .ok()
    };
    let (year, month, day) = (part(4), part(2), part(2));
    if parts.next().is_some() {
        return Err(message());
    }
    let serial = DateSystem::Date1900
        .serial_of_date(
            i64::from(year.ok_or_else(message)?),
            month.ok_or_else(message)?,
            day.ok_or_else(message)?,
        )
        .ok_or_else(message)?;
    i32::try_from(serial).map(f64::from).map_err(|_| message())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_file_selects_rules_by_name_and_by_namespace_and_sets_parameters() {
        let settings = Settings::from_toml(
            r#"
select = ["perfectxl/", "sheetrs/nested-if"]
ignore = ["perfectxl/hidden-rows", "perfectxl/double-count"]
severity = "weakness"

[parameters]
max_sheets = 60
nested_calls = { risk = 9 }
avoid_sheet_names = ["hoja"]
today = 2026-12-04
excelint_share = 1
"#,
        )
        .expect("settings");
        assert_eq!(settings.severity, Severity::Weakness);
        assert_eq!(settings.config.max_sheets, 60);
        assert_eq!(
            settings.config.nested_calls,
            Steps {
                weakness: 5,
                risk: 9
            }
        );
        assert_eq!(settings.config.avoid_sheet_names, ["hoja"]);
        assert_eq!(settings.config.today, Some(46_360.0));
        assert!((settings.config.excelint_share - 1.0).abs() < f64::EPSILON);
        let selected = settings.selected().expect("selection");
        assert!(selected.contains("perfectxl/hidden-columns"));
        assert!(selected.contains("sheetrs/nested-if"));
        assert!(!selected.contains("perfectxl/hidden-rows"));
        assert!(!selected.contains("perfectxl/double-count"));
        assert!(!selected.contains("sheetrs/many-sheets"));
        assert!(!selected.contains("excelint/inconsistent-reference"));
    }

    #[test]
    fn an_empty_file_is_every_rule_with_the_defaults() {
        let settings = Settings::from_toml("").expect("settings");
        assert_eq!(settings, Settings::default());
        assert_eq!(
            settings.selected().expect("selection").len(),
            rules::ids().len()
        );
    }

    #[test]
    fn what_is_not_a_setting_is_refused_with_its_line() {
        for (text, message) in [
            ("selct = []", "line 1: selct is not a setting"),
            (
                "select = [\"perfectxl/no-such-rule\"]",
                "line 1: perfectxl/no-such-rule in select names no rule",
            ),
            (
                "\nignore = [\"perfectxl/hidden\"]",
                "line 2: perfectxl/hidden in ignore names no rule",
            ),
            (
                "select = [\"perfect\"]",
                "line 1: perfect in select names no rule",
            ),
            (
                "severity = \"error\"",
                "line 1: severity is one of risk, weakness or observation",
            ),
            (
                "[parameters]\nmax_sheet = 3",
                "line 2: max_sheet is not a parameter",
            ),
            (
                "[parameters]\nmax_sheets = -1",
                "line 2: max_sheets is a whole number",
            ),
            (
                "[parameters]\nmax_sheets = \"3\"",
                "line 2: max_sheets is a whole number",
            ),
            (
                "[parameters]\noperations = { weakness = 9, risk = 2 }",
                "line 2: operations is a table",
            ),
            (
                "[parameters]\noperations = { weak = 9 }",
                "line 2: operations is a table",
            ),
            (
                "[parameters]\nexcelint_share = 2.0",
                "line 2: excelint_share is a number from 0 to 1",
            ),
            (
                "[parameters]\ntoday = 2026-12-04T10:00:00",
                "line 2: today is a date",
            ),
            (
                "[parameters]\ntoday = \"2026-02-30\"",
                "line 2: today is a date",
            ),
            (
                "select = \"perfectxl\"",
                "line 1: select is a list of strings",
            ),
            ("select = [", "TOML parse error"),
        ] {
            let error = Settings::from_toml(text).expect_err(text).to_string();
            assert!(error.starts_with(message), "{text}: {error}");
        }
    }

    #[test]
    fn a_day_is_a_serial_or_a_date() {
        assert_eq!(parse_today("46360"), Ok(46_360.0));
        assert_eq!(parse_today("1900-03-01"), Ok(61.0));
        for text in [
            "2026-13-01",
            "2026-1-01",
            "26-01-01",
            "2026-01-01-01",
            "inf",
            "today",
        ] {
            assert!(parse_today(text).is_err(), "{text}");
        }
    }
}
