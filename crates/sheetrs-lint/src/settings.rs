//! The file of settings of the linter: which rules run, the least serious severity that is reported and the
//! parameters of the rules. The format is described in `docs/specs/lint/settings.md`.

use std::collections::HashSet;
use std::fmt;

use toml_edit::{Document, Item, TableLike};

use crate::{Config, RuleId, Severity, Steps, rules};

/// The namespaces of the identifiers of the rules, which select every rule that they hold.
pub(crate) const NAMESPACES: [&str; 3] = ["perfectxl", "excelint", "sheetrs"];

/// The parameters that a sheet cannot set, because their rules look at the whole workbook.
const WORKBOOK_PARAMETERS: [&str; 1] = ["max_sheets"];

/// The keys of `[parameters]`, the fields of [`Config`].
const PARAMETERS: [&str; 13] = [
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
    /// The selectors of the rules that report nothing about a sheet, by the name of the sheet.
    pub ignore_on_sheets: Vec<(String, Vec<String>)>,
}

impl Default for Settings {
    fn default() -> Self {
        Self {
            config: Config::default(),
            select: None,
            ignore: Vec::new(),
            severity: Severity::Observation,
            ignore_on_sheets: Vec::new(),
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
        let mut sheets = None;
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
                // Read once the parameters of every sheet are known.
                "sheets" => sheets = Some(item),
                _ => {
                    return Err(error(format!(
                        "{key} is not a setting; the settings are select, ignore, severity, parameters \
                         and sheets"
                    )));
                }
            }
        }
        if let Some(item) = sheets {
            settings.read_sheets(item, &at)?;
        }
        settings
            .select_rules()
            .map_err(|(list, SettingsError(message))| {
                at(document.as_table().get(list).and_then(Item::span), message)
            })?;
        Ok(settings)
    }

    /// Reads the tables `[sheets."<name>"]`, each with the rules that are ignored on the sheet and the
    /// parameters that it does not share with the others.
    fn read_sheets(
        &mut self,
        sheets: &Item,
        at: &impl Fn(Option<std::ops::Range<usize>>, String) -> SettingsError,
    ) -> Result<(), SettingsError> {
        let not_tables = |item: &Item| {
            at(
                item.span(),
                "sheets holds a table for each sheet: [sheets.\"<name>\"]".to_owned(),
            )
        };
        let table = sheets.as_table_like().ok_or_else(|| not_tables(sheets))?;
        for (sheet, item) in table.iter() {
            let own = item.as_table_like().ok_or_else(|| not_tables(item))?;
            for (key, item) in own.iter() {
                let error = |message: String| at(item.span(), message);
                match key {
                    "ignore" => {
                        let ignore = strings(item, key).map_err(error)?;
                        let ids = rules::ids();
                        if let Some(unknown) = ignore
                            .iter()
                            .find(|selector| matching(&ids, selector).is_empty())
                        {
                            return Err(error(format!("{unknown} in ignore names no rule")));
                        }
                        self.ignore_on_sheets.push((sheet.to_owned(), ignore));
                    }
                    "parameters" => {
                        let table = item
                            .as_table_like()
                            .ok_or_else(|| error(format!("{key} is a table")))?;
                        if let Some((name, item)) = table
                            .iter()
                            .find(|(name, _)| WORKBOOK_PARAMETERS.contains(name))
                        {
                            return Err(at(
                                item.span(),
                                format!("{name} is a parameter of the workbook, not of a sheet"),
                            ));
                        }
                        let mut config = Config {
                            sheets: Vec::new(),
                            ..self.config.clone()
                        };
                        read_parameters(table, &mut config, at)?;
                        self.config.sheets.push((sheet.to_owned(), config));
                    }
                    _ => {
                        return Err(error(format!(
                            "{key} is not a setting of a sheet; they are ignore and parameters"
                        )));
                    }
                }
            }
        }
        Ok(())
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
            let found = matching(&ids, selector);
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

/// The identifiers of `ids` that the selector, an identifier or a namespace, selects.
pub(crate) fn matching(ids: &[RuleId], selector: &str) -> Vec<RuleId> {
    let namespace = selector.strip_suffix('/').unwrap_or(selector);
    ids.iter()
        .copied()
        .filter(|id| {
            *id == selector
                || (NAMESPACES.contains(&namespace)
                    && id
                        .strip_prefix(namespace)
                        .is_some_and(|rest| rest.starts_with('/')))
        })
        .collect()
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

#[cfg(test)]
mod tests {
    use super::*;

    const SELECTION: &str = r#"
select = ["perfectxl/", "sheetrs/nested-if"]
ignore = ["perfectxl/hidden-rows", "perfectxl/double-count"]
severity = "weakness"

[parameters]
max_sheets = 60
nested_calls = { risk = 9 }
avoid_sheet_names = ["hoja"]
excelint_share = 1
"#;

    #[test]
    fn a_file_sets_the_severity() {
        let settings = Settings::from_toml(SELECTION).expect("settings");
        assert_eq!(settings.severity, Severity::Weakness);
    }

    #[test]
    fn a_file_sets_the_limit_of_sheets() {
        let settings = Settings::from_toml(SELECTION).expect("settings");
        assert_eq!(settings.config.max_sheets, 60);
    }

    #[test]
    fn a_file_sets_the_steps_it_names_and_leaves_the_others() {
        let settings = Settings::from_toml(SELECTION).expect("settings");
        assert_eq!(
            settings.config.nested_calls,
            Steps {
                weakness: 5,
                risk: 9
            }
        );
    }

    #[test]
    fn a_file_sets_the_names_of_sheets_to_avoid() {
        let settings = Settings::from_toml(SELECTION).expect("settings");
        assert_eq!(settings.config.avoid_sheet_names, ["hoja"]);
    }

    #[test]
    fn a_file_sets_the_share_of_the_excelint_rules() {
        let settings = Settings::from_toml(SELECTION).expect("settings");
        assert!((settings.config.excelint_share - 1.0).abs() < f64::EPSILON);
    }

    #[test]
    fn a_file_selects_the_rules_of_a_namespace() {
        let selected = Settings::from_toml(SELECTION)
            .expect("settings")
            .selected()
            .expect("selection");
        assert!(selected.contains("perfectxl/hidden-columns"));
    }

    #[test]
    fn a_file_selects_a_rule_by_name() {
        let selected = Settings::from_toml(SELECTION)
            .expect("settings")
            .selected()
            .expect("selection");
        assert!(selected.contains("sheetrs/nested-if"));
    }

    #[test]
    fn a_file_ignores_the_rules_it_names() {
        let selected = Settings::from_toml(SELECTION)
            .expect("settings")
            .selected()
            .expect("selection");
        assert!(!selected.contains("perfectxl/hidden-rows"));
        assert!(!selected.contains("perfectxl/double-count"));
    }

    #[test]
    fn a_file_leaves_out_the_rules_that_it_does_not_select() {
        let selected = Settings::from_toml(SELECTION)
            .expect("settings")
            .selected()
            .expect("selection");
        assert!(!selected.contains("sheetrs/many-sheets"));
        assert!(!selected.contains("excelint/inconsistent-reference"));
    }

    #[test]
    fn an_empty_file_is_the_default_settings() {
        let settings = Settings::from_toml("").expect("settings");
        assert_eq!(settings, Settings::default());
    }

    #[test]
    fn an_empty_file_selects_every_rule() {
        let settings = Settings::from_toml("").expect("settings");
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
                "[parameters]\ntoday = 2026-12-04",
                "line 2: today is not a parameter",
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
}
