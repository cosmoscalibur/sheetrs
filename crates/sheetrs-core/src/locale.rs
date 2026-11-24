//! Locales: the separators, names and symbols that reading and showing a value depend on.
//!
//! The data of each locale is a table that is written from what `LibreOffice` reports
//! (`locale_data.rs`), so no library of the system is read. A locale comes from an explicit tag, from
//! the document, or from the environment of the process, and any of its separators can be set.

use std::sync::Arc;

use crate::locale_data::LOCALES;

/// The order of the parts of a date that is written with numbers.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum DateOrder {
    /// `31/12/2024`
    DayMonthYear,
    /// `12/31/2024`
    MonthDayYear,
    /// `2024/12/31`
    YearMonthDay,
}

/// What the table of a locale holds.
#[derive(Debug, PartialEq, Eq)]
pub(crate) struct LocaleData {
    pub language: &'static str,
    pub country: &'static str,
    pub decimal: char,
    pub group: char,
    pub list: char,
    pub am: &'static str,
    pub pm: &'static str,
    pub months: [&'static str; 12],
    pub months_short: [&'static str; 12],
    /// From Sunday.
    pub days: [&'static str; 7],
    pub days_short: [&'static str; 7],
    pub currency_symbol: &'static str,
    pub currency_symbol_first: bool,
    pub currency_parentheses: bool,
    pub date_order: DateOrder,
    /// The patterns that a date is accepted in, with `D`, `M` and `Y` for its parts.
    pub date_patterns: &'static [&'static str],
}

/// A tag that names no locale of the tables.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct UnknownLocale(pub String);

impl std::fmt::Display for UnknownLocale {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        write!(formatter, "the locale {:?} has no table", self.0)
    }
}

impl std::error::Error for UnknownLocale {}

/// The locale a calculation reads and shows values in. The numbers, the dates and the money can
/// each follow a locale of their own, as the categories of the environment do, and each separator
/// can be set apart from them.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Locale {
    numeric: &'static LocaleData,
    time: &'static LocaleData,
    monetary: &'static LocaleData,
    decimal: Option<char>,
    group: Option<char>,
    list: Option<char>,
    currency_symbol: Option<Arc<str>>,
}

impl Default for Locale {
    /// `en_US`, the locale that the engine replicates.
    fn default() -> Self {
        Self::en_us()
    }
}

fn find(language: &str, country: &str) -> Option<&'static LocaleData> {
    LOCALES.iter().find(|data| {
        data.language.eq_ignore_ascii_case(language) && data.country.eq_ignore_ascii_case(country)
    })
}

/// The region of a language that a tag without one stands for, as the oracle reads it.
const DEFAULT_REGIONS: &[(&str, &str)] = &[("en", "US"), ("es", "ES")];

/// The table of a tag in the form of BCP 47 (`es-CO`) or of POSIX (`es_CO.UTF-8@euro`); `C`, `POSIX`
/// and an empty tag are `en_US`, and a language without a region is the one of `DEFAULT_REGIONS`.
fn parse(tag: &str) -> Result<&'static LocaleData, UnknownLocale> {
    let trimmed = tag.trim();
    let unknown = || UnknownLocale(tag.to_owned());
    let base = trimmed.split(['.', '@']).next().ok_or_else(unknown)?;
    if base.is_empty() || base == "C" || base == "POSIX" {
        return find("en", "US").ok_or_else(unknown);
    }
    let Some((language, country)) = base.split_once(['-', '_']) else {
        return DEFAULT_REGIONS
            .iter()
            .find(|(known, _)| known.eq_ignore_ascii_case(base))
            .and_then(|(known, country)| find(known, country))
            .ok_or_else(unknown);
    };
    find(language, country).ok_or_else(unknown)
}

impl Locale {
    fn of(data: &'static LocaleData) -> Self {
        Self {
            numeric: data,
            time: data,
            monetary: data,
            decimal: None,
            group: None,
            list: None,
            currency_symbol: None,
        }
    }

    /// `en_US`.
    #[must_use]
    pub fn en_us() -> Self {
        Self::of(find("en", "US").unwrap_or(&LOCALES[0]))
    }

    /// The locale of a tag, in the form of BCP 47 (`es-CO`) or of POSIX (`es_CO.UTF-8`).
    ///
    /// # Errors
    ///
    /// [`UnknownLocale`] when the tag names no locale of the tables.
    pub fn from_tag(tag: &str) -> Result<Self, UnknownLocale> {
        parse(tag).map(Self::of)
    }

    /// The locale that the variables of an environment give, as `get` reads them: for each of the
    /// numbers (`LC_NUMERIC`), the dates (`LC_TIME`) and the money (`LC_MONETARY`), the first of
    /// `LC_ALL`, its own variable and `LANG` that is set and not empty. A value that names no locale
    /// of the tables is `en_US`, as an unknown one is `C` in POSIX.
    pub fn from_environment(get: impl Fn(&str) -> Option<String>) -> Self {
        let category = |name: &str| {
            ["LC_ALL", name, "LANG"]
                .iter()
                .filter_map(|variable| get(variable))
                .find(|value| !value.trim().is_empty())
                .map_or_else(
                    || find("en", "US").unwrap_or(&LOCALES[0]),
                    |value| parse(&value).unwrap_or(find("en", "US").unwrap_or(&LOCALES[0])),
                )
        };
        Self {
            numeric: category("LC_NUMERIC"),
            time: category("LC_TIME"),
            monetary: category("LC_MONETARY"),
            decimal: None,
            group: None,
            list: None,
            currency_symbol: None,
        }
    }

    /// The locale of the environment of the process.
    #[must_use]
    pub fn from_system() -> Self {
        Self::from_environment(|name| std::env::var(name).ok())
    }

    /// The tags of the locales that have a table.
    pub fn supported() -> impl Iterator<Item = String> {
        LOCALES
            .iter()
            .map(|data| format!("{}-{}", data.language, data.country))
    }

    /// The tag of the locale of the numbers, as `es-CO`.
    #[must_use]
    pub fn tag(&self) -> String {
        format!("{}-{}", self.numeric.language, self.numeric.country)
    }

    /// The same locale with another decimal separator.
    #[must_use]
    pub fn with_decimal(mut self, separator: char) -> Self {
        self.decimal = Some(separator);
        self
    }

    /// The same locale with another separator of thousands.
    #[must_use]
    pub fn with_group(mut self, separator: char) -> Self {
        self.group = Some(separator);
        self
    }

    /// The same locale with another separator of the arguments of a function.
    #[must_use]
    pub fn with_list(mut self, separator: char) -> Self {
        self.list = Some(separator);
        self
    }

    /// The same locale with another currency symbol.
    #[must_use]
    pub fn with_currency_symbol(mut self, symbol: &str) -> Self {
        self.currency_symbol = Some(Arc::from(symbol));
        self
    }

    /// The same locale with the dates and the names of its months and days of `other`.
    #[must_use]
    pub fn with_time_of(mut self, other: &Self) -> Self {
        self.time = other.time;
        self
    }

    /// The decimal separator.
    #[must_use]
    pub fn decimal(&self) -> char {
        self.decimal.unwrap_or(self.numeric.decimal)
    }

    /// The separator of thousands.
    #[must_use]
    pub fn group(&self) -> char {
        self.group.unwrap_or(self.numeric.group)
    }

    /// The separator of the arguments of a function.
    #[must_use]
    pub fn list(&self) -> char {
        self.list.unwrap_or(self.numeric.list)
    }

    /// The text that stands for the hours before noon.
    #[must_use]
    pub fn am(&self) -> &'static str {
        self.time.am
    }

    /// The text that stands for the hours from noon.
    #[must_use]
    pub fn pm(&self) -> &'static str {
        self.time.pm
    }

    /// The name of the month `month` (from 1), whole or abbreviated.
    #[must_use]
    pub fn month_name(&self, month: usize, short: bool) -> &'static str {
        let names = if short {
            &self.time.months_short
        } else {
            &self.time.months
        };
        names
            .get(month.wrapping_sub(1))
            .copied()
            .unwrap_or_default()
    }

    /// The name of the day of the week `day` (0 is Sunday), whole or abbreviated.
    #[must_use]
    pub fn day_name(&self, day: usize, short: bool) -> &'static str {
        let names = if short {
            &self.time.days_short
        } else {
            &self.time.days
        };
        names.get(day).copied().unwrap_or_default()
    }

    /// The month that a name, whole or abbreviated and without regard to case, stands for (from 1).
    #[must_use]
    pub fn month_of_name(&self, name: &str) -> Option<usize> {
        let lowered = name.to_lowercase();
        let found = |names: &[&str; 12]| {
            names
                .iter()
                .position(|candidate| candidate.to_lowercase() == lowered)
        };
        found(&self.time.months)
            .or_else(|| found(&self.time.months_short))
            .map(|at| at + 1)
    }

    /// The patterns that a date is accepted in, with `D`, `M` and `Y` for its parts and any other
    /// character as it is (`D.M.Y`, `M/D/Y`, `Y年M月D日`).
    #[must_use]
    pub fn date_patterns(&self) -> &'static [&'static str] {
        self.time.date_patterns
    }

    /// The order of the parts of a date written with numbers.
    #[must_use]
    pub fn date_order(&self) -> DateOrder {
        self.time.date_order
    }

    /// The symbol of the currency.
    #[must_use]
    pub fn currency_symbol(&self) -> &str {
        self.currency_symbol
            .as_deref()
            .unwrap_or(self.monetary.currency_symbol)
    }

    /// Whether the symbol of the currency goes before the amount.
    #[must_use]
    pub fn currency_symbol_first(&self) -> bool {
        self.monetary.currency_symbol_first
    }

    /// Whether a negative amount of money is written between parentheses and not with a sign.
    #[must_use]
    pub fn currency_parentheses(&self) -> bool {
        self.monetary.currency_parentheses
    }
}
