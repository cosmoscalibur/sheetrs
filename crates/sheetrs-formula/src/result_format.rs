//! The number format that a formula gives its result, which a cell of the `General` format takes.

use std::collections::HashMap;
use std::sync::Arc;

use sheetrs_core::{CellPos, Locale, TypedKind};

use crate::ast::{Argument, Binary, Expr, Function, Kind, Link, Unary};
use crate::cell_format::{self, Mark};
use crate::eval::{Choices, Site, compile, referenced};
use crate::format::split_sections;
use crate::resolve::{Resolved, resolve};

/// The number format of the cell at a position of the sheet at an index, `General` included.
pub type FormatOf<'a> = dyn Fn(usize, CellPos) -> Arc<str> + 'a;

/// What a format writes, which decides how it mixes with another.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Class {
    Currency,
    Date,
    Time,
    DateTime,
    Percent,
    /// Decimals alone, which an operator keeps over a date and an aggregate leaves.
    Number,
    /// A fraction or an exponent, which only the cells that take a value as it is take.
    Other,
    /// A cell of the General format, which no result takes.
    General,
}

#[derive(Debug, Clone, PartialEq, Eq)]
struct Deduced {
    class: Class,
    code: Arc<str>,
}

/// What a calculation keeps to deduce the formats of its results: the codes of its locale and what
/// the codes it has read write.
#[derive(Debug)]
pub struct ResultFormats {
    standard: Standard,
    classes: HashMap<Arc<str>, Option<Class>>,
}

/// The codes that the office gives the results, which are those it gives what is typed.
#[derive(Debug)]
struct Standard {
    percent: Option<Deduced>,
    date: Option<Deduced>,
    date_time: Option<Deduced>,
    time: Option<Deduced>,
    duration: Option<Deduced>,
    currency: Option<Deduced>,
    scientific: Option<Deduced>,
}

/// Which cell of a rectangle gives an aggregate its format.
#[derive(Debug, Clone, Copy)]
enum Corner {
    First,
    Last,
}

/// One formula whose format is being deduced.
struct Deduction<'a, 'b> {
    standard: &'a Standard,
    classes: &'a mut HashMap<Arc<str>, Option<Class>>,
    site: &'a Site<'b>,
    sheets: &'a [&'a str],
    /// What the calculation of the formula chose.
    choices: &'a Choices,
    format_of: &'a FormatOf<'a>,
}

impl ResultFormats {
    /// The formats of a calculation in `locale`.
    #[must_use]
    pub fn new(locale: &Locale) -> Self {
        let standard = |class, kind| {
            locale.typed_code(kind).map(|code| Deduced {
                class,
                code: sheetrs_io::office_number_format(&code).into(),
            })
        };
        Self {
            standard: Standard {
                percent: standard(Class::Percent, TypedKind::Percent),
                date: standard(Class::Date, TypedKind::Date),
                date_time: standard(Class::DateTime, TypedKind::DateTime),
                time: standard(Class::Time, TypedKind::Time),
                duration: standard(Class::Time, TypedKind::Elapsed),
                currency: standard(Class::Currency, TypedKind::Currency),
                scientific: standard(Class::Other, TypedKind::Scientific),
            },
            classes: HashMap::new(),
        }
    }

    /// The code of the number format that the result of `expression` takes at `site`, or `None`
    /// when it takes none. `choices` is what the calculation of the formula chose (see
    /// [`Compiled::evaluate_choosing`](crate::Compiled::evaluate_choosing)), `sheets` the names of
    /// the sheets of the workbook, and `format_of` gives the format of the cells that the
    /// expression reads.
    pub fn of(
        &mut self,
        expression: &Expr,
        choices: &Choices,
        site: &Site<'_>,
        sheets: &[&str],
        format_of: &FormatOf<'_>,
    ) -> Option<Arc<str>> {
        let mut deduction = Deduction {
            standard: &self.standard,
            classes: &mut self.classes,
            site,
            sheets,
            choices,
            format_of,
        };
        deduction
            .of(expression)
            .filter(|found| found.class != Class::General)
            .map(|found| found.code)
    }
}

impl Deduction<'_, '_> {
    fn of(&mut self, expression: &Expr) -> Option<Deduced> {
        match &expression.kind {
            Kind::Reference(_) | Kind::Name { .. } | Kind::TableReference { .. } => {
                self.of_cells(expression, None)
            }
            Kind::Group(inner, _) => self.of(inner),
            // A plus leaves what it takes; a minus keeps the format of what a function or an
            // operator wrote, as its standard code, and none of that of a cell.
            Kind::Unary(signs, inner) => {
                if signs.iter().all(|sign| sign.operator == Unary::Plus) {
                    self.of(inner)
                } else if self.cells(inner) {
                    None
                } else {
                    let found = self.of(inner)?;
                    self.standard(&found)
                }
            }
            Kind::Percent(inner, signs) => match self.of(inner) {
                Some(found) if found.class == Class::Currency => {
                    if signs.len() == 1 && self.cells(inner) {
                        Some(found)
                    } else {
                        self.standard.currency.clone()
                    }
                }
                _ => self.standard.percent.clone(),
            },
            // A range that a `:` builds gives its cells.
            Kind::Chain { links, .. } if ranges(links) => {
                let area = self.choices.area(links)?;
                self.of_area(area, None)
            }
            Kind::Chain { first, links } => {
                let mut left = self.of(first);
                for link in links {
                    let right = self.of(&link.operand);
                    left = combine(link.operator, left, right, self.standard);
                }
                left
            }
            Kind::Call {
                function: Function::Known(name),
                arguments,
                ..
            } => self.of_call(name, arguments),
            _ => None,
        }
    }

    /// Whether `expression` gives cells and not a value.
    fn cells(&self, expression: &Expr) -> bool {
        match &expression.kind {
            Kind::Reference(_) | Kind::Name { .. } | Kind::TableReference { .. } => true,
            Kind::Group(inner, _) => self.cells(inner),
            Kind::Unary(signs, inner) => {
                signs.iter().all(|sign| sign.operator == Unary::Plus) && self.cells(inner)
            }
            Kind::Call { arguments, .. } => self.choices.area(arguments).is_some(),
            Kind::Chain { links, .. } => ranges(links) && self.choices.area(links).is_some(),
            _ => false,
        }
    }

    /// The standard code of what `found` writes.
    fn standard(&self, found: &Deduced) -> Option<Deduced> {
        match found.class {
            Class::Currency => self.standard.currency.clone(),
            Class::Percent => self.standard.percent.clone(),
            Class::Date => self.standard.date.clone(),
            Class::Time => self.standard.time.clone(),
            Class::DateTime => self.standard.date_time.clone(),
            // The standard codes of the fractions and of the exponents.
            Class::Other if found.code.contains('/') => Some(Deduced {
                class: Class::Other,
                code: "# ?/?".into(),
            }),
            Class::Other => self.standard.scientific.clone(),
            Class::Number | Class::General => None,
        }
    }

    /// The format of the cell that `expression` refers to; of a rectangle, the one at `corner`,
    /// and none without a corner.
    fn of_cells(&mut self, expression: &Expr, corner: Option<Corner>) -> Option<Deduced> {
        let area = match &expression.kind {
            Kind::Reference(reference) => resolve(reference, self.sheets, self.site.sheet),
            _ => referenced(
                &compile(expression, self.sheets, self.site.sheet),
                self.site,
            ),
        }?;
        self.of_area(area, corner)
    }

    /// The format of the cell of `area` at `corner`; none for several cells without a corner.
    fn of_area(&mut self, area: Resolved, corner: Option<Corner>) -> Option<Deduced> {
        let one = area.rows.0 == area.rows.1 && area.columns.0 == area.columns.1;
        let (row, col) = match corner {
            _ if one => (area.rows.0, area.columns.0),
            Some(Corner::First) => (area.rows.0, area.columns.0),
            Some(Corner::Last) => (area.rows.1, area.columns.1),
            None => return None,
        };
        let code = (self.format_of)(area.sheets.0, CellPos { row, col });
        let class = if &*code == "General" {
            Some(Class::General)
        } else if let Some(class) = self.classes.get(&code) {
            *class
        } else {
            let class = class_of(&code);
            self.classes.insert(Arc::clone(&code), class);
            class
        };
        class.map(|class| Deduced { class, code })
    }

    /// The format of an aggregate of `argument`, which takes one only from cells: none of a number
    /// with decimals, and the standard code of a percentage.
    fn of_aggregate(&mut self, argument: &Expr, corner: Corner) -> Option<Deduced> {
        if !self.cells(argument) {
            return None;
        }
        let found = self.of_argument(argument, corner)?;
        match found.class {
            Class::Number | Class::General => None,
            Class::Percent => self.standard.percent.clone(),
            _ => Some(found),
        }
    }

    fn of_argument(&mut self, argument: &Expr, corner: Corner) -> Option<Deduced> {
        match &argument.kind {
            Kind::Reference(_) | Kind::Name { .. } | Kind::TableReference { .. } => {
                self.of_cells(argument, Some(corner))
            }
            Kind::Group(inner, _) | Kind::Unary(_, inner) => self.of_argument(inner, corner),
            Kind::Call { arguments, .. } => {
                let area = self.choices.area(arguments)?;
                self.of_area(area, Some(corner))
            }
            Kind::Chain { links, .. } => {
                let area = self.choices.area(links)?;
                self.of_area(area, Some(corner))
            }
            _ => None,
        }
    }

    fn of_call(&mut self, name: &str, arguments: &[Argument]) -> Option<Deduced> {
        let argument = |at: usize| arguments.get(at).map(|argument| &argument.value);
        match name {
            "DATE" | "TODAY" | "EASTERSUNDAY" => self.standard.date.clone(),
            "NOW" => self.standard.date_time.clone(),
            "TIME" => self.standard.time.clone(),
            "IRR" | "MIRR" | "NOMINAL" | "RATE" => self.standard.percent.clone(),
            "CUMIPMT" | "CUMPRINC" | "DB" | "DDB" | "FV" | "IPMT" | "NPV" | "PMT" | "PPMT"
            | "PV" | "SLN" | "SYD" | "VDB" => self.standard.currency.clone(),
            "WORKDAY.INTL" => self
                .of(argument(0)?)
                .filter(|found| found.class == Class::Date)
                .or_else(|| self.standard.date.clone()),
            "SUM" => self.of_aggregate(argument(0)?, Corner::Last),
            "SUMSQ" | "PRODUCT" | "AVERAGE" | "AVERAGEA" | "MIN" | "MINA" | "MAX" | "MAXA" => {
                self.of_aggregate(argument(0)?, Corner::First)
            }
            "SUBTOTAL" | "AGGREGATE" => {
                let value = compile(argument(0)?, self.sheets, self.site.sheet).evaluate(self.site);
                let sheetrs_core::Value::Number(number) = value else {
                    return None;
                };
                // The average, the greatest, the least, the product and the sum.
                let kind = if name == "SUBTOTAL" {
                    number % 100.0
                } else {
                    number
                };
                if ![1.0, 4.0, 5.0, 6.0, 9.0].contains(&kind) {
                    return None;
                }
                let data = argument(if name == "SUBTOTAL" { 1 } else { 2 })?;
                self.of_aggregate(data, Corner::First)
            }
            "IF" | "CHOOSE" => self.of_chosen(arguments, false),
            // The value that is passed through is standardized, and the one in its place is not.
            "IFERROR" | "IFNA" => {
                let passed = self.choices.taken(arguments) == Some(0);
                self.of_chosen(arguments, passed)
            }
            "IFS" | "SWITCH" | "XLOOKUP" => self.of_chosen(arguments, true),
            "INDEX" | "OFFSET" | "INDIRECT" => {
                let area = self.choices.area(arguments)?;
                self.of_area(area, None)
            }
            _ => None,
        }
    }

    /// The format of what a function that chooses gave: that of the cell it gave, else that of the
    /// argument it took, which is written with the standard code where `standard` says.
    fn of_chosen(&mut self, arguments: &[Argument], standard: bool) -> Option<Deduced> {
        if let Some(area) = self.choices.area(arguments) {
            return self.of_area(area, None);
        }
        let taken = &arguments.get(self.choices.taken(arguments)?)?.value;
        let found = self.of(taken)?;
        // Cells that were taken and did not come out as cells give no format.
        if self.cells(taken) {
            None
        } else if standard {
            self.standard(&found)
        } else {
            Some(found)
        }
    }
}

/// Whether the chain of `links` builds a range.
fn ranges(links: &[Link]) -> bool {
    links.iter().any(|link| link.operator == Binary::Range)
}

/// The format of `left` and `right` joined by `operator`.
fn combine(
    operator: Binary,
    left: Option<Deduced>,
    right: Option<Deduced>,
    standard: &Standard,
) -> Option<Deduced> {
    let is = |found: &Option<Deduced>, class: Class| {
        found.as_ref().is_some_and(|found| found.class == class)
    };
    match operator {
        Binary::Multiply | Binary::Divide => {
            if is(&left, Class::Currency)
                && !(operator == Binary::Divide && is(&right, Class::Currency))
            {
                left
            } else if operator == Binary::Multiply && is(&right, Class::Currency) {
                right
            } else {
                None
            }
        }
        Binary::Add | Binary::Subtract => {
            if is(&left, Class::Currency) {
                return left;
            }
            if is(&right, Class::Currency) {
                return right;
            }
            let moment = |found: &Option<Deduced>| {
                found
                    .as_ref()
                    .map(|found| found.class)
                    .filter(|class| matches!(class, Class::Date | Class::Time | Class::DateTime))
            };
            match (moment(&left), moment(&right)) {
                (Some(Class::Time), Some(Class::Time))
                | (Some(Class::DateTime), Some(Class::DateTime)) => standard.duration.clone(),
                (Some(Class::Date | Class::DateTime), Some(Class::Time))
                | (Some(Class::Time), Some(Class::Date | Class::DateTime)) => {
                    standard.date_time.clone()
                }
                (Some(_), Some(_)) => None,
                (Some(class), None) | (None, Some(class)) => {
                    let other = if moment(&left).is_some() { right } else { left };
                    // The office writes a time and a cell of the General format with the clock
                    // of 12 hours, in the locales that write `TIME` with the one of 24 too.
                    let general = is(&other, Class::General);
                    // A number of a format of its own keeps it over a date.
                    other
                        .filter(|found| found.class == Class::Number)
                        .or_else(|| match class {
                            Class::Date => standard.date.clone(),
                            Class::Time if general => Some(Deduced {
                                class: Class::Time,
                                code: "HH:MM:SS AM/PM".into(),
                            }),
                            Class::Time => standard.time.clone(),
                            _ => standard.date_time.clone(),
                        })
                }
                (None, None) => (is(&left, Class::Percent) || is(&right, Class::Percent))
                    .then(|| standard.percent.clone())
                    .flatten(),
            }
        }
        _ => None,
    }
}

/// What the code `code` writes; `None` for texts and booleans.
fn class_of(code: &str) -> Option<Class> {
    let section = split_sections(code).into_iter().next()?;
    if section.eq_ignore_ascii_case("general") || code == "BOOLEAN" {
        return None;
    }
    let found = cell_format::scan(&section);
    Some(if found.has(Mark::Text) {
        return None;
    } else if found.has(Mark::Date) {
        let lower = section.to_ascii_lowercase();
        let day = lower.contains('y') || lower.contains('d');
        let hour = lower.contains('h') || lower.contains("ss");
        match (day, hour) {
            (true, true) => Class::DateTime,
            (false, true) => Class::Time,
            _ => Class::Date,
        }
    } else if found.has(Mark::CurrencySymbol) {
        Class::Currency
    } else if found.has(Mark::Percent) {
        Class::Percent
    } else if found.has(Mark::Fraction) || found.has(Mark::Exponent) {
        Class::Other
    } else {
        Class::Number
    })
}
