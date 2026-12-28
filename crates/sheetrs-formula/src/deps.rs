//! The cells that a formula reads.

use std::borrow::Cow;
use std::collections::BTreeSet;

use sheetrs_core::CellPos;

use crate::ast::{Binary, Expr, Function, Kind};
use crate::resolve::{Resolved, resolve};
use crate::{shift, visit};

/// A name that a workbook defines, with its expression read.
#[derive(Debug, Clone)]
pub struct Defined {
    /// The name.
    pub name: String,
    /// The place of the sheet the name belongs to; `None` for a name of the workbook.
    pub scope: Option<usize>,
    /// What the name stands for.
    pub expression: Expr,
    /// The cell that its relative references are written from.
    pub base: CellPos,
}

/// The rectangles of cells that `expression` reads, for a formula in the sheet at `current` of a
/// workbook whose sheets are called `sheets` and whose names are `names`; a name stands for the
/// cells its expression reads, as the formula of the cell `at` sees them. The same rectangle may
/// be listed more than once.
#[must_use]
pub fn precedents(
    expression: &Expr,
    sheets: &[&str],
    current: usize,
    at: CellPos,
    names: &[Defined],
) -> Vec<Resolved> {
    reads(expression, sheets, current, at, names).areas
}

/// What a formula reads and which of its calls depend on more than the values of the cells.
#[derive(Debug, Clone, Default)]
pub struct Reads {
    /// The rectangles of cells that the formula reads, as [`precedents`] lists them.
    pub areas: Vec<Resolved>,
    /// The rectangles that the formula names in a call that looks at where a reference is (`ROW`,
    /// `COLUMN`, `ROWS`, `COLUMNS`, `ISFORMULA`, `FORMULA`) and not at its cells, so that they are
    /// not in `areas`. A name it uses is not looked into.
    pub places: Vec<Resolved>,
    /// Whether it calls a function that is calculated again on every load, directly or through
    /// the names it reads.
    pub volatile: bool,
    /// Whether, directly or through the names it reads, it calls `SUBTOTAL` with a code that
    /// leaves out the rows hidden by hand (101 to 111) or `AGGREGATE` with an option that does (1,
    /// 3, 5 and 7), so that the rows being hidden or shown changes its result. A code or an option
    /// that is not a number written in the call is taken as one that leaves them out, since the
    /// cell it comes from can hold any of them.
    pub hand_hidden: bool,
    /// Whether, directly or through the names it reads, it calls `SUBTOTAL` with a code that
    /// leaves out the rows that a filter hides (1 to 11 and 101 to 111) or `AGGREGATE` with an
    /// option that does (1, 3, 5 and 7), so that a filter hiding or showing rows changes its
    /// result. A code or an option that is not a number written in the call counts as in
    /// `hand_hidden`.
    pub filtered: bool,
    /// The cells that its calls of `INDIRECT` and `OFFSET` may read besides those of `areas`,
    /// directly or through the names it reads.
    pub reach: Reach,
}

/// The cells that formulas may read through `INDIRECT` and `OFFSET`.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum Reach {
    /// Any cell of these sheets and no other: `OFFSET` does not leave the sheet of the reference it
    /// starts from. No sheet when there is no such call.
    Sheets(BTreeSet<usize>),
    /// Any cell: a call of `INDIRECT`, or of `OFFSET` from something that no sheet bounds, such as
    /// a condition or a name that a `LET` binds.
    Anywhere,
}

impl Default for Reach {
    fn default() -> Self {
        Self::Sheets(BTreeSet::new())
    }
}

impl Reach {
    /// Adds the cells of `other`.
    pub fn merge(&mut self, other: Self) {
        match (&mut *self, other) {
            (Self::Sheets(sheets), Self::Sheets(more)) => sheets.extend(more),
            _ => *self = Self::Anywhere,
        }
    }
}

/// Everything that [`Reads`] tells about `expression`, for a formula in the sheet at `current` of
/// a workbook whose sheets are called `sheets` and whose names are `names`, in one walk of it. The
/// cell `at` of the formula moves the references of the names that are not absolute.
#[must_use]
pub fn reads(
    expression: &Expr,
    sheets: &[&str],
    current: usize,
    at: CellPos,
    names: &[Defined],
) -> Reads {
    let mut found = Vec::new();
    let mut places = Vec::new();
    let mut walk = Walk {
        sheets,
        current,
        at,
        names,
        expanding: Vec::new(),
        bound: Vec::new(),
        volatile: false,
        left_out: LeftOut::default(),
        reach: Reach::default(),
        found: &mut found,
        places: &mut places,
    };
    walk.expression(expression);
    let (volatile, left_out, reach) = (walk.volatile, walk.left_out, walk.reach);
    Reads {
        areas: found,
        places,
        volatile,
        hand_hidden: left_out.hand_hidden,
        filtered: left_out.filtered,
        reach,
    }
}

/// Whether a code or an option of a call leaves out the rows of one kind.
type Leaves = fn(f64) -> bool;

/// Which rows the calls of an expression leave out of what they add up.
#[derive(Clone, Copy, Default)]
struct LeftOut {
    /// The rows hidden by hand.
    hand_hidden: bool,
    /// The rows that a filter hides.
    filtered: bool,
}

impl LeftOut {
    /// What the call `name(arguments)` leaves out.
    fn of_call(name: &str, arguments: &[crate::ast::Argument]) -> Self {
        let (place, hand_hidden, filtered): (usize, Leaves, Leaves) = match name {
            "SUBTOTAL" => (
                0,
                |code| (101.0..112.0).contains(&code),
                |code| (1.0..12.0).contains(&code) || (101.0..112.0).contains(&code),
            ),
            "AGGREGATE" => {
                let option: Leaves = |option| matches!(option, 1.0 | 3.0 | 5.0 | 7.0);
                (1, option, option)
            }
            _ => return Self::default(),
        };
        match arguments.get(place).map(|argument| &argument.value.kind) {
            Some(Kind::Number(number)) => Self {
                hand_hidden: hand_hidden(number.trunc()),
                filtered: filtered(number.trunc()),
            },
            _ => Self {
                hand_hidden: true,
                filtered: true,
            },
        }
    }

    fn merge(&mut self, other: Self) {
        self.hand_hidden |= other.hand_hidden;
        self.filtered |= other.filtered;
    }
}

/// Whether `expression` calls one of the functions `wanted`, by their name in `LibreOffice`; the
/// names it reads are not looked into.
pub(crate) fn calls_any(expression: &Expr, wanted: &[&str]) -> bool {
    match &expression.kind {
        Kind::Call {
            function,
            arguments,
            ..
        } => {
            matches!(function, Function::Known(name) if wanted.contains(&name.as_str()))
                || arguments
                    .iter()
                    .any(|argument| calls_any(&argument.value, wanted))
        }
        Kind::Unary(_, inner) | Kind::Percent(inner, _) | Kind::Group(inner, _) => {
            calls_any(inner, wanted)
        }
        Kind::Chain { first, links } => {
            calls_any(first, wanted) || links.iter().any(|link| calls_any(&link.operand, wanted))
        }
        Kind::Array(rows, _) => rows
            .iter()
            .flatten()
            .any(|(item, _)| calls_any(item, wanted)),
        Kind::Number(_)
        | Kind::Text(_)
        | Kind::Boolean(_)
        | Kind::Error(_)
        | Kind::Reference(_)
        | Kind::ReferenceError(_)
        | Kind::Name { .. }
        | Kind::TableReference { .. }
        | Kind::Missing => false,
    }
}

/// The functions that the oracle calculates again whenever it loads the cell, and whose readers it
/// calculates again with them, by their name in `LibreOffice`.
const VOLATILE: [&str; 12] = [
    "NOW",
    "TODAY",
    "RAND",
    "RANDBETWEEN",
    "RANDARRAY",
    "OFFSET",
    "INDIRECT",
    "INFO",
    "CELL",
    "FORMULA",
    "HYPERLINK",
    "FILTERXML",
];

/// Whether a reference of `expression` has an end that moves with the cell that reads it.
fn has_relative_reference(expression: &Expr) -> bool {
    let mut found = false;
    visit(expression, &mut |kind| {
        if let Kind::Reference(reference) = kind {
            found |= !reference.area.is_absolute();
        }
    });
    found
}

/// The parts of `expression` whose cells can be in the reference it gives: not the positions of
/// `INDEX`, the index of `CHOOSE` or the condition of `IF`. `OFFSET` and `INDIRECT` give none, since
/// a formula that calls one is calculated again in every calculation.
fn result_parts(expression: &Expr) -> Vec<&Expr> {
    match &expression.kind {
        Kind::Group(inner, _) => result_parts(inner),
        Kind::Chain { first, links } => std::iter::once(first.as_ref())
            .chain(links.iter().map(|link| &link.operand))
            .flat_map(result_parts)
            .collect(),
        Kind::Call {
            function: Function::Known(name),
            arguments,
            ..
        } => {
            let values = arguments.iter().map(|argument| &argument.value);
            match name.as_str() {
                "OFFSET" | "INDIRECT" => Vec::new(),
                "INDEX" => values.take(1).flat_map(result_parts).collect(),
                "XLOOKUP" => values.skip(2).take(1).flat_map(result_parts).collect(),
                "IF" | "CHOOSE" | "IFS" | "SWITCH" => {
                    values.skip(1).flat_map(result_parts).collect()
                }
                "IFERROR" | "IFNA" => values.flat_map(result_parts).collect(),
                _ => vec![expression],
            }
        }
        _ => vec![expression],
    }
}

struct Walk<'a> {
    sheets: &'a [&'a str],
    current: usize,
    /// The cell of the formula.
    at: CellPos,
    names: &'a [Defined],
    /// The names being expanded, which stops a name that refers to itself.
    expanding: Vec<usize>,
    /// The names that a `LET` binds around the part being read, which are not names of the
    /// workbook.
    bound: Vec<String>,
    /// Whether a function that is calculated again on every load was found.
    volatile: bool,
    /// The rows that the calls found leave out.
    left_out: LeftOut,
    /// What the calls of `INDIRECT` and `OFFSET` found may read.
    reach: Reach,
    found: &'a mut Vec<Resolved>,
    /// The rectangles named where only their place is looked at, outside the names.
    places: &'a mut Vec<Resolved>,
}

/// The expression inside the groups that surround it.
fn strip_groups(expression: &Expr) -> &Expr {
    match &expression.kind {
        Kind::Group(inner, _) => strip_groups(inner),
        _ => expression,
    }
}

impl<'a> Walk<'a> {
    fn expression(&mut self, expression: &Expr) {
        match &expression.kind {
            Kind::Reference(reference) => {
                if let Some(area) = resolve(reference, self.sheets, self.current) {
                    self.found.push(area);
                }
            }
            Kind::Name { text, .. } => self.name(text),
            Kind::Call {
                function,
                arguments,
                ..
            } => {
                let binds = matches!(function, Function::Known(name) if name == "LET");
                self.volatile |=
                    matches!(function, Function::Known(name) if VOLATILE.contains(&name.as_str()));
                if let Function::Known(name) = function {
                    self.left_out.merge(LeftOut::of_call(name, arguments));
                    let unbounded = match name.as_str() {
                        "INDIRECT" => true,
                        "OFFSET" => !arguments
                            .first()
                            .is_some_and(|base| self.bound_by_sheet(&base.value)),
                        _ => false,
                    };
                    if unbounded {
                        self.reach = Reach::Anywhere;
                    }
                }
                // These functions look at where a reference is, or at its formula, and not at
                // the values of its cells.
                let by_position = matches!(
                    function,
                    Function::Known(name)
                        if matches!(name.as_str(), "ROW" | "COLUMN" | "ROWS" | "COLUMNS" | "ISFORMULA" | "FORMULA")
                );
                let outer = self.bound.len();
                let mut waiting: Option<String> = None;
                for (at, argument) in arguments.iter().enumerate() {
                    let is_name_place = binds && at % 2 == 0 && at + 1 < arguments.len();
                    if let (true, Kind::Name { text, .. }) = (is_name_place, &argument.value.kind) {
                        waiting = Some(text.clone());
                        continue;
                    }
                    if by_position && self.place_of(&argument.value) {
                        // Taken as a place: its cells are not read.
                    } else {
                        self.expression(&argument.value);
                    }
                    if let Some(name) = waiting.take() {
                        self.bound.push(name);
                    }
                }
                self.bound.truncate(outer);
            }
            Kind::Unary(_, inner) | Kind::Percent(inner, _) | Kind::Group(inner, _) => {
                self.expression(inner);
            }
            Kind::Chain { first, links } => {
                self.expression(first);
                for link in links {
                    self.expression(&link.operand);
                }
                if links.iter().any(|link| link.operator == Binary::Range) {
                    self.span(expression);
                }
            }
            Kind::Array(rows, _) => {
                for (item, _) in rows.iter().flatten() {
                    self.expression(item);
                }
            }
            Kind::Number(_)
            | Kind::Text(_)
            | Kind::Boolean(_)
            | Kind::Error(_)
            | Kind::ReferenceError(_)
            // Expanded before the walk, since it depends on the tables of the workbook.
            | Kind::TableReference { .. }
            | Kind::Missing => {}
        }
    }

    /// Adds to the reach the sheets of the reference that `base`, where an `OFFSET` starts, can
    /// give, and tells whether they are all it can be.
    fn bound_by_sheet(&mut self, base: &Expr) -> bool {
        match &base.kind {
            Kind::Reference(reference) => {
                if let Some(area) = resolve(reference, self.sheets, self.current)
                    && let Reach::Sheets(sheets) = &mut self.reach
                {
                    sheets.extend(area.sheets.0..=area.sheets.1);
                }
                true
            }
            Kind::ReferenceError(_) => true,
            Kind::Group(inner, _) => self.bound_by_sheet(inner),
            Kind::Chain { first, links } => {
                links.iter().all(|link| {
                    matches!(
                        link.operator,
                        Binary::Range | Binary::Union | Binary::Intersection
                    )
                }) && self.bound_by_sheet(first)
                    && links.iter().all(|link| self.bound_by_sheet(&link.operand))
            }
            Kind::Call {
                function: Function::Known(name),
                arguments,
                ..
            } if name == "OFFSET" || name == "INDEX" => arguments
                .first()
                .is_some_and(|argument| self.bound_by_sheet(&argument.value)),
            Kind::Name { text, .. } => {
                // A `LET` shadows the names of the workbook, whatever case it is written in.
                if self
                    .bound
                    .iter()
                    .any(|bound| sheetrs_core::is_same_name(bound, text))
                {
                    return false;
                }
                let names = self
                    .names
                    .iter()
                    .map(|name| (name.name.as_str(), name.scope));
                let Some(found) = crate::resolve::find_name_among(text, self.current, &names)
                else {
                    return false;
                };
                if self.expanding.contains(&found) {
                    return true;
                }
                let body = self.body(found);
                self.expanding.push(found);
                let bounded = self.bound_by_sheet(&body);
                self.expanding.pop();
                bounded
            }
            _ => false,
        }
    }

    /// Adds, for each sheet, the rectangle around the ends of the ranges of `chain`, which reads
    /// the cells between them; no reference names those.
    fn span(&mut self, chain: &Expr) {
        let start = self.found.len();
        for part in result_parts(chain) {
            self.expression(part);
        }
        let mut spans: Vec<Resolved> = Vec::new();
        for area in self.found.drain(start..) {
            match spans.iter_mut().find(|span| span.sheets == area.sheets) {
                Some(span) => {
                    span.rows = (span.rows.0.min(area.rows.0), span.rows.1.max(area.rows.1));
                    span.columns = (
                        span.columns.0.min(area.columns.0),
                        span.columns.1.max(area.columns.1),
                    );
                }
                None => spans.push(area),
            }
        }
        self.found.extend(spans);
    }

    /// Records the rectangle that `expression` names, through the groups around it and through a
    /// name whose expression is a reference, and tells whether it did. Anything else is not a place.
    fn place_of(&mut self, expression: &Expr) -> bool {
        match &expression.kind {
            Kind::Group(inner, _) => self.place_of(inner),
            Kind::Reference(reference) => {
                if self.expanding.is_empty()
                    && let Some(area) = resolve(reference, self.sheets, self.current)
                {
                    self.places.push(area);
                }
                true
            }
            Kind::Name { text, .. } => {
                if self.bound.iter().any(|bound| bound == text) {
                    return false;
                }
                let names = self
                    .names
                    .iter()
                    .map(|name| (name.name.as_str(), name.scope));
                let Some(found) = crate::resolve::find_name_among(text, self.current, &names)
                else {
                    return false;
                };
                if self.expanding.contains(&found) {
                    return false;
                }
                let body = self.body(found);
                let Kind::Reference(reference) = &strip_groups(&body).kind else {
                    return false;
                };
                if self.expanding.is_empty()
                    && let Some(area) = resolve(reference, self.sheets, self.current)
                {
                    self.places.push(area);
                }
                true
            }
            _ => false,
        }
    }

    /// The expression of the name at `found`, as the cell of the formula sees it.
    fn body(&self, found: usize) -> Cow<'a, Expr> {
        let names = self.names;
        let Defined {
            expression, base, ..
        } = &names[found];
        if !has_relative_reference(expression) {
            return Cow::Borrowed(expression);
        }
        Cow::Owned(shift(
            expression,
            i64::from(self.at.row) - i64::from(base.row),
            i64::from(self.at.col) - i64::from(base.col),
        ))
    }

    fn name(&mut self, text: &str) {
        if self.bound.iter().any(|bound| bound == text) {
            return;
        }
        let names = self
            .names
            .iter()
            .map(|name| (name.name.as_str(), name.scope));
        let Some(found) = crate::resolve::find_name_among(text, self.current, &names) else {
            return;
        };
        if self.expanding.contains(&found) {
            return;
        }
        self.expanding.push(found);
        let body = self.body(found);
        let saved = std::mem::take(&mut self.bound);
        self.expression(&body);
        self.bound = saved;
        self.expanding.pop();
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::{Context, Dialect, parse};

    const ORIGIN: CellPos = CellPos { row: 0, col: 0 };

    fn read(text: &str) -> Expr {
        parse(text, Dialect::Ooxml, Context::default()).expect("a formula")
    }

    /// The name `Total`, which refers to `S2!$B$1:$B$3`, and the context that reads it.
    fn total() -> ([Defined; 1], Context<'static>) {
        (
            [Defined {
                name: "Total".to_owned(),
                scope: None,
                base: CellPos { row: 0, col: 0 },
                expression: read("S2!$B$1:$B$3"),
            }],
            Context {
                names: &["Total"],
                sheets: None,
            },
        )
    }

    #[test]
    fn the_cells_of_a_range_are_read_in_the_order_they_are_written() {
        let (names, context) = total();
        let expression = parse("SUM(A1:A2)+Total", Dialect::Ooxml, context).expect("a formula");
        let found = precedents(&expression, &["S1", "S2"], 0, ORIGIN, &names);
        assert_eq!(found[0].sheets, (0, 0));
        assert_eq!(found[0].rows, (0, 1));
    }

    #[test]
    fn a_range_with_an_end_that_a_function_gives_reads_the_cells_between_its_ends() {
        let found = precedents(&read("SUM(A1:INDEX(C1:C9,3))"), &["S1"], 0, ORIGIN, &[]);
        assert!(
            found
                .iter()
                .any(|area| area.columns == (0, 2) && area.rows == (0, 8))
        );
    }

    #[test]
    fn a_range_between_two_references_reads_the_cells_between_them() {
        let found = precedents(&read("SUM(A1:B:B)"), &["S1"], 0, ORIGIN, &[]);
        assert!(
            found
                .iter()
                .any(|area| area.columns == (0, 1) && area.rows.0 == 0 && area.rows.1 > 0)
        );
    }

    #[test]
    fn the_position_given_to_index_is_not_an_end_of_a_range() {
        let found = precedents(&read("SUM(A1:INDEX(B1:B5,Z100))"), &["S1"], 0, ORIGIN, &[]);
        assert!(!found.iter().any(|area| area.columns == (0, 25)));
    }

    #[test]
    fn the_cells_that_a_name_refers_to_are_read_through_the_name() {
        let (names, context) = total();
        let expression = parse("SUM(A1:A2)+Total", Dialect::Ooxml, context).expect("a formula");
        let found = precedents(&expression, &["S1", "S2"], 0, ORIGIN, &names);
        assert_eq!(found.len(), 2);
        assert_eq!(found[1].sheets, (1, 1));
        assert_eq!(found[1].columns, (1, 1));
    }

    #[test]
    fn a_function_that_gives_only_a_position_does_not_read_the_cells() {
        let expression = read("ROW(A1:A3)+COLUMN(B2)+SUM(C1)+ROWS(D1:D2)");
        let found = precedents(&expression, &["S1"], 0, ORIGIN, &[]);
        assert_eq!(found.len(), 1);
        assert_eq!(found[0].columns, (2, 2));
    }

    #[test]
    fn a_position_function_over_a_group_or_a_name_reads_only_the_cells_of_the_others() {
        let (names, context) = total();
        let text = "ROW((A1:A3))+ROWS(Total)+COLUMN(((B2)))+SUM(C1)";
        let expression = parse(text, Dialect::Ooxml, context).expect("a formula");
        let found = reads(&expression, &["S1", "S2"], 0, ORIGIN, &names);
        assert_eq!(found.areas.len(), 1);
        assert_eq!(found.areas[0].columns, (2, 2));
    }

    #[test]
    fn a_position_function_over_a_group_or_a_name_reads_the_place_of_each() {
        let (names, context) = total();
        let text = "ROW((A1:A3))+ROWS(Total)+COLUMN(((B2)))+SUM(C1)";
        let expression = parse(text, Dialect::Ooxml, context).expect("a formula");
        let found = reads(&expression, &["S1", "S2"], 0, ORIGIN, &names);
        assert_eq!(found.places.len(), 3);
        assert_eq!(found.places[1].sheets, (1, 1));
    }

    #[test]
    fn a_name_defined_by_let_is_not_a_name_of_the_workbook() {
        let names = [Defined {
            name: "x".to_owned(),
            scope: None,
            base: CellPos { row: 0, col: 0 },
            expression: read("B5"),
        }];
        let context = Context {
            names: &["x"],
            sheets: None,
        };
        let expression = parse("_xlfn.LET(x,A1,x+1)", Dialect::Ooxml, context).expect("a formula");
        let found = precedents(&expression, &["S1"], 0, ORIGIN, &names);
        assert_eq!(found.len(), 1);
        assert_eq!(found[0].rows, (0, 0));
    }

    fn depends_on_hand_hidden_rows(text: &str) -> bool {
        let defined = [Defined {
            name: "Visible".to_owned(),
            scope: None,
            base: CellPos { row: 0, col: 0 },
            expression: read("SUBTOTAL(109,A1:A3)"),
        }];
        let context = Context {
            names: &["Visible"],
            sheets: None,
        };
        let expression = parse(text, Dialect::Ooxml, context).expect("a formula");
        reads(&expression, &["S1"], 0, ORIGIN, &defined).hand_hidden
    }

    #[test]
    fn a_formula_depends_on_hidden_rows_through_its_subtotals_that_skip_them() {
        for text in [
            "SUBTOTAL(101,A1:A3)",
            "1+SUBTOTAL(111.9,A1:A3)",
            "SUBTOTAL(B1,A1:A3)",
        ] {
            assert!(depends_on_hand_hidden_rows(text), "{text}");
        }
    }

    #[test]
    fn a_formula_depends_on_hidden_rows_through_the_aggregates_that_skip_them() {
        for text in [
            "_xlfn.AGGREGATE(9,1,A1:A3)",
            "_xlfn.AGGREGATE(9,7,A1:A3)",
            "_xlfn.AGGREGATE(9,B1,A1:A3)",
        ] {
            assert!(depends_on_hand_hidden_rows(text), "{text}");
        }
    }

    #[test]
    fn a_formula_depends_on_hidden_rows_through_a_name_that_skips_them() {
        assert!(depends_on_hand_hidden_rows("Visible+1"));
    }

    #[test]
    fn a_formula_that_keeps_the_hidden_rows_does_not_depend_on_them() {
        for text in [
            "SUBTOTAL(9,A1:A3)",
            "SUBTOTAL(100,A1:A3)",
            "SUBTOTAL(112,A1:A3)",
            "_xlfn.AGGREGATE(9,0,A1:A3)",
            "_xlfn.AGGREGATE(9,4,A1:A3)",
            "_xlfn.AGGREGATE(9,6,A1:A3)",
            "SUM(A1:A3)",
        ] {
            assert!(!depends_on_hand_hidden_rows(text), "{text}");
        }
    }

    fn depends_on_filtered_rows(text: &str) -> bool {
        let defined = [Defined {
            name: "Visible".to_owned(),
            scope: None,
            base: CellPos { row: 0, col: 0 },
            expression: read("SUBTOTAL(9,A1:A3)"),
        }];
        let context = Context {
            names: &["Visible"],
            sheets: None,
        };
        let expression = parse(text, Dialect::Ooxml, context).expect("a formula");
        reads(&expression, &["S1"], 0, ORIGIN, &defined).filtered
    }

    #[test]
    fn a_formula_depends_on_filtered_rows_through_its_subtotals_and_names() {
        for text in [
            "SUBTOTAL(1,A1:A3)",
            "SUBTOTAL(9,A1:A3)",
            "1+SUBTOTAL(11.9,A1:A3)",
            "SUBTOTAL(101,A1:A3)",
            "SUBTOTAL(B1,A1:A3)",
            "_xlfn.AGGREGATE(9,5,A1:A3)",
            "_xlfn.AGGREGATE(9,B1,A1:A3)",
            "Visible+1",
        ] {
            assert!(depends_on_filtered_rows(text), "{text}");
        }
    }

    #[test]
    fn a_formula_that_does_not_skip_the_filtered_rows_does_not_depend_on_them() {
        for text in [
            "SUBTOTAL(0,A1:A3)",
            "SUBTOTAL(12,A1:A3)",
            "SUBTOTAL(100,A1:A3)",
            "_xlfn.AGGREGATE(9,0,A1:A3)",
            "_xlfn.AGGREGATE(9,4,A1:A3)",
            "_xlfn.AGGREGATE(9,6,A1:A3)",
            "SUM(A1:A3)",
        ] {
            assert!(!depends_on_filtered_rows(text), "{text}");
        }
    }

    fn is_volatile(text: &str) -> bool {
        let defined = [Defined {
            name: "Range".to_owned(),
            scope: None,
            base: CellPos { row: 0, col: 0 },
            expression: read("OFFSET(A1,0,0,3,1)"),
        }];
        let context = Context {
            names: &["Range"],
            sheets: None,
        };
        let expression = parse(text, Dialect::Ooxml, context).expect("a formula");
        reads(&expression, &["S1"], 0, ORIGIN, &defined).volatile
    }

    #[test]
    fn a_formula_is_volatile_through_a_call_of_a_volatile_function() {
        for text in [
            "NOW()",
            "IF(A1,1,(TODAY()))",
            "{1,RAND()}",
            "-INDIRECT(\"A1\")",
            "CELL(\"width\",A1)",
            "CELL(\"address\")",
            "INFO(\"system\")",
        ] {
            assert!(is_volatile(text), "{text}");
        }
    }

    #[test]
    fn a_formula_is_volatile_through_a_name_that_is_volatile() {
        assert!(is_volatile("SUM(Range)"));
    }

    #[test]
    fn a_formula_without_a_volatile_call_is_not_volatile() {
        for text in ["SUM(A1:A3)", "IF(A1,1,2)", "_xludf.NOW()"] {
            assert!(!is_volatile(text), "{text}");
        }
    }
}
