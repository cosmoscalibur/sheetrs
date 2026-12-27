//! Locales: the separators, names and symbols that reading and showing a value depend on.
//!
//! The data of each locale is a table that is written from what `LibreOffice` reports
//! (`locale_data.rs`), so no library of the system is read. A locale comes from an explicit tag or
//! from the document, and any of its separators can be set.

use std::borrow::Cow;
use std::sync::Arc;

use crate::locale_data::LOCALES;

/// What a typed value is, for the number format that it gives its cell. The order is that of the
/// columns of `data/typed_formats.tsv`.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum TypedKind {
    /// A number with a percent sign.
    Percent,
    /// A date written with numbers as the locale writes it, or with the name of a month.
    Date,
    /// Such a date with a time of the day.
    DateTime,
    /// A date of ISO 8601.
    IsoDate,
    /// A date of ISO 8601 and a time after a space.
    IsoDateTime,
    /// A date of ISO 8601 and a time after a `T`.
    IsoInstant,
    /// A time of the day.
    Time,
    /// A time of 24 hours or more.
    Elapsed,
    /// Minutes and seconds with a fraction.
    Minutes,
    /// A number with an exponent.
    Scientific,
    /// An amount with the symbol of the currency.
    Currency,
}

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
    /// The Windows language identifier that `[$-LCID]` names the locale by, when the oracle reads one for it.
    pub lcid: Option<u32>,
    /// The sizes of the groups of digits from the right: the first and then the one that repeats.
    pub grouping: &'static [u8],
    pub decimal: char,
    pub fraction_of_second: char,
    pub group: char,
    pub list: char,
    pub am: &'static str,
    pub pm: &'static str,
    /// What goes between the day of the week and the rest of a long date.
    pub day_of_week_separator: &'static str,
    pub months: [&'static str; 12],
    pub months_short: [&'static str; 12],
    /// From Sunday.
    pub days: [&'static str; 7],
    pub days_short: [&'static str; 7],
    pub currency_symbol: &'static str,
    /// The formats of an amount of money, and of a negative one, with `#` for the number and `¤`
    /// for the symbol of the currency.
    pub currency_formats: [&'static str; 2],
    pub date_order: DateOrder,
    /// The patterns that a date is accepted in, with `D`, `M` and `Y` for its parts.
    pub date_patterns: &'static [&'static str],
    pub writes_day_first: bool,
    pub boolean_words: (&'static str, &'static str),
    pub typed_formats: [&'static str; 11],
    /// The date as the edit line writes it alone, with `DD`, `MM` and `YYYY` for its parts.
    pub edit_date: &'static str,
    /// The date as the edit line writes it before a time.
    pub edit_date_timed: &'static str,
    /// Whether the time of the locale is one of twelve hours, with the text of `am` or `pm`.
    pub twelve_hour_clock: bool,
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

/// The locale a calculation reads and shows values in, whose separators can each be set apart
/// from its table.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Locale {
    data: &'static LocaleData,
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

/// What the oracle reads an identifier of a language alone as in a format (`[$-11]`), with the language, and the country
/// when it has one (`lcid_primary_observations.tsv`): the reading of an identifier, so several can name one language.
/// The identifiers above `3FF` that it writes for a language (`[$-7C14]` for `nb`) are here too, because it reads
/// them back as that language, and are also in `LANGUAGE_ONLY_IDENTIFIERS`, the writing of a language. It ignores
/// every other identifier (`[$-1A]`, `[$-2E]`, `[$-7]`), and `[$-14]`, which it reads as `no-NO`, is the identifier of
/// a locale of the table.
const LANGUAGE_IDENTIFIERS: &[(u32, &str, Option<&str>)] = &[
    (0x4, "zh", Some("CN")),
    (0x9, "en", None),
    (0xD, "he", None),
    (0x11, "ja", None),
    (0x18, "ro", None),
    (0x1E, "th", None),
    (0x20, "ur", None),
    (0x39, "hi", None),
    (0x45, "bn", None),
    (0x47, "gu", None),
    (0x48, "or", None),
    (0x49, "ta", None),
    (0x4A, "te", None),
    (0x4B, "kn", None),
    (0x4C, "ml", None),
    (0x4D, "as", None),
    (0x4E, "mr", None),
    (0x51, "bo", None),
    (0x53, "km", None),
    (0x54, "lo", None),
    (0x55, "my", None),
    (0x5B, "si", None),
    (0x5E, "am", None),
    (0x61, "ne", None),
    (0xFF, "zxx", None),
    (0x245, "mai", None),
    (0x460, "ks", None),
    (0x611, "eo", None),
    (0x612, "ia", None),
    (0x697, "ie", None),
    (0x6B4, "ab", None),
    (0x6C1A, "sr", None),
    (0x703B, "smn", None),
    (0x743B, "sms", None),
    (0x7804, "zh", None),
    (0x7814, "nn", None),
    (0x781A, "bs", None),
    (0x783B, "sma", None),
    (0x7850, "mn", None),
    (0x7C14, "nb", None),
    (0x7C28, "tg", None),
    (0x7C2E, "dsb", None),
    (0x7C3B, "smj", None),
    (0x7C43, "uz", None),
    (0x7C5D, "iu", None),
    (0xF851, "dz", None),
];

/// The identifier that the oracle writes in a format for a language that has no country
/// (`lcid_language_observations.tsv`), the writing of a language; for the other languages it writes none.
const LANGUAGE_ONLY_IDENTIFIERS: &[(&str, u32)] = &[
    ("ab", 0x6B4),
    ("ar", 0x1),
    ("bs", 0x781A),
    ("dsb", 0x7C2E),
    ("dz", 0xF851),
    ("en", 0x9),
    ("eo", 0x611),
    ("eu", 0x42D),
    ("ia", 0x612),
    ("ie", 0x697),
    ("iu", 0x7C5D),
    ("ks", 0x460),
    ("la", 0x476),
    ("mn", 0x7850),
    ("nb", 0x7C14),
    ("nn", 0x7814),
    ("sma", 0x783B),
    ("smj", 0x7C3B),
    ("smn", 0x703B),
    ("sms", 0x743B),
    ("sr", 0x6C1A),
    ("tg", 0x7C28),
    ("uz", 0x7C43),
    ("zh", 0x7804),
    ("zxx", 0xFF),
];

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
            data,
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

    /// The tags of the locales that have a table.
    pub fn supported() -> impl Iterator<Item = String> {
        LOCALES
            .iter()
            .map(|data| format!("{}-{}", data.language, data.country))
    }

    /// The locale that a Windows language identifier names (`0x409` is `en-US`).
    #[must_use]
    pub fn from_lcid(lcid: u32) -> Option<Self> {
        LOCALES
            .iter()
            .find(|data| data.lcid == Some(lcid))
            .map(Self::of)
    }

    /// The Windows language identifier of the locale of a language and a country, or the one that the oracle writes
    /// for the language alone (`0x9` of English) when `country` is `None`.
    #[must_use]
    pub fn lcid_of(language: &str, country: Option<&str>) -> Option<u32> {
        match country {
            Some(country) => find(language, country).and_then(|data| data.lcid),
            None => LANGUAGE_ONLY_IDENTIFIERS
                .iter()
                .find(|(named, _)| named.eq_ignore_ascii_case(language))
                .map(|(_, lcid)| *lcid),
        }
    }

    /// The language, and the country when it has one, that an identifier of a language alone is read as (`0x9` is
    /// `en`); `None` for the identifiers that the oracle ignores.
    #[must_use]
    pub fn language_of_lcid(lcid: u32) -> Option<(&'static str, Option<&'static str>)> {
        LANGUAGE_IDENTIFIERS
            .iter()
            .find(|(listed, ..)| *listed == lcid)
            .map(|(_, language, country)| (*language, *country))
    }

    /// The sizes of the groups of digits of the locale from the right: the first and then the one that repeats.
    #[must_use]
    pub fn grouping(&self) -> &'static [u8] {
        self.data.grouping
    }

    /// Whether a text that writes a number with the digits of another script is that number, as
    /// in the locales of the Asian and complex scripts.
    #[must_use]
    pub fn reads_native_digits(&self) -> bool {
        matches!(
            self.data.language,
            "ar" | "bn"
                | "bo"
                | "dz"
                | "gu"
                | "he"
                | "hi"
                | "ja"
                | "km"
                | "kn"
                | "ko"
                | "lo"
                | "ml"
                | "mr"
                | "my"
                | "ne"
                | "or"
                | "pa"
                | "ta"
                | "te"
                | "th"
                | "zh"
        )
    }

    /// The zero of the digits that `FIXED` writes, when they are not the Latin ones.
    #[must_use]
    pub fn fixed_zero_digit(&self) -> Option<char> {
        (self.data.language == "my").then_some('\u{1040}')
    }

    /// The words that a text writes true and false with.
    #[must_use]
    pub fn boolean_words(&self) -> (&'static str, &'static str) {
        self.data.boolean_words
    }

    /// The code of the number format that a cell of the General format takes with a typed value of
    /// `kind`; `None` when it keeps the General format.
    #[must_use]
    pub fn typed_code(&self, kind: TypedKind) -> Option<Cow<'static, str>> {
        let code = self.data.typed_formats[kind as usize];
        if code.is_empty() {
            return None;
        }
        // A symbol set apart from the locale takes the place of the one in the code.
        let own = format!("[${}-", self.data.currency_symbol);
        Some(match self.currency_symbol.as_deref() {
            Some(symbol) if kind == TypedKind::Currency => {
                code.replace(&own, &format!("[${symbol}-")).into()
            }
            _ => code.into(),
        })
    }

    /// The boolean that `text` writes with the words of the locale, in any case.
    #[must_use]
    pub fn boolean_of(&self, text: &str) -> Option<bool> {
        // Turkish and Azeri keep the dot of an `i` in its capital.
        let dotted = matches!(self.language(), "tr" | "az");
        let is_word = |word: &str| {
            text.chars()
                .map(|letter| match letter {
                    'i' if dotted => '\u{130}',
                    other => other,
                })
                .flat_map(char::to_uppercase)
                .eq(word.chars())
        };
        let (truth, falsehood) = self.boolean_words();
        if is_word(truth) {
            Some(true)
        } else {
            is_word(falsehood).then_some(false)
        }
    }

    /// The word that the locale writes `flag` with.
    #[must_use]
    pub fn boolean_word(&self, flag: bool) -> &'static str {
        let (truth, falsehood) = self.boolean_words();
        if flag { truth } else { falsehood }
    }

    /// The language of the locale, as `es`.
    #[must_use]
    pub fn language(&self) -> &'static str {
        self.data.language
    }

    /// The country of the locale, as `CO`.
    #[must_use]
    pub fn country(&self) -> &'static str {
        self.data.country
    }

    /// The tag of the locale, as `es-CO`.
    #[must_use]
    pub fn tag(&self) -> String {
        format!("{}-{}", self.data.language, self.data.country)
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

    /// Whether `separator` goes before the fraction of a second in a time: the decimal separator
    /// does, and so does the one of the locale for hundredths of a second.
    #[must_use]
    pub fn separates_seconds(&self, separator: char) -> bool {
        // The Arabic decimal separator is read as a full stop.
        let read = |own: char| if own == '\u{66b}' { '.' } else { own };
        separator == read(self.decimal()) || separator == read(self.data.fraction_of_second)
    }

    /// The decimal separator.
    #[must_use]
    pub fn decimal(&self) -> char {
        self.decimal.unwrap_or(self.data.decimal)
    }

    /// The separator of thousands.
    #[must_use]
    pub fn group(&self) -> char {
        self.group.unwrap_or(self.data.group)
    }

    /// The separator of the arguments of a function.
    #[must_use]
    pub fn list(&self) -> char {
        self.list.unwrap_or(self.data.list)
    }

    /// The text that stands for the hours before noon.
    #[must_use]
    pub fn am(&self) -> &'static str {
        self.data.am
    }

    /// The text that stands for the hours from noon.
    #[must_use]
    pub fn pm(&self) -> &'static str {
        self.data.pm
    }

    /// What goes between the day of the week and the rest of a long date (`NNNN` in a format).
    #[must_use]
    pub fn day_of_week_separator(&self) -> &'static str {
        self.data.day_of_week_separator
    }

    /// The name of the month `month` (from 1), whole or abbreviated.
    #[must_use]
    pub fn month_name(&self, month: usize, short: bool) -> &'static str {
        let names = if short {
            &self.data.months_short
        } else {
            &self.data.months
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
            &self.data.days_short
        } else {
            &self.data.days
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
        found(&self.data.months)
            .or_else(|| found(&self.data.months_short))
            .map(|at| at + 1)
    }

    /// The patterns that a date is accepted in, with `D`, `M` and `Y` for its parts and any other
    /// character as it is (`D.M.Y`, `M/D/Y`, `Y年M月D日`).
    #[must_use]
    pub fn date_patterns(&self) -> &'static [&'static str] {
        self.data.date_patterns
    }

    /// The date as the edit line writes it alone, with `DD`, `MM` and `YYYY` for its parts.
    #[must_use]
    pub fn edit_date(&self) -> &'static str {
        self.data.edit_date
    }

    /// The date as the edit line writes it before a time.
    #[must_use]
    pub fn edit_date_timed(&self) -> &'static str {
        self.data.edit_date_timed
    }

    /// Whether the edit line writes a time of the day with the text of [`Locale::am`] or [`Locale::pm`].
    #[must_use]
    pub fn twelve_hour_clock(&self) -> bool {
        self.data.twelve_hour_clock
    }

    /// Whether the short date of the locale writes the day before the month and the year.
    #[must_use]
    pub fn writes_day_first(&self) -> bool {
        self.data.writes_day_first
    }

    /// The order of the parts of a date written with numbers.
    #[must_use]
    pub fn date_order(&self) -> DateOrder {
        self.data.date_order
    }

    /// The symbol of the currency.
    #[must_use]
    pub fn currency_symbol(&self) -> &str {
        self.currency_symbol
            .as_deref()
            .unwrap_or(self.data.currency_symbol)
    }

    /// The amount of money that `amount`, a number with no sign, is, with its symbol where the
    /// locale writes it and its sign when `negative`.
    #[must_use]
    pub fn money(&self, amount: &str, negative: bool) -> String {
        self.currency_format(negative)
            .replacen('#', amount, 1)
            .replace('¤', self.currency_symbol())
    }

    /// The format of an amount of money, or of a negative one, with `#` for the number and `¤` for
    /// the symbol of the currency.
    #[must_use]
    pub fn currency_format(&self, negative: bool) -> &'static str {
        self.data.currency_formats[usize::from(negative)]
    }
}
