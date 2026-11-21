//! The cells that a formula reads.

use crate::ast::{Expr, Function, Kind};
use crate::resolve::{Resolved, find_name, resolve};

/// A name that a workbook defines, with its expression read.
#[derive(Debug, Clone)]
pub struct Defined {
    /// The name.
    pub name: String,
    /// The place of the sheet the name belongs to; `None` for a name of the workbook.
    pub scope: Option<usize>,
    /// What the name stands for.
    pub expression: Expr,
}

/// The rectangles of cells that `expression` reads, for a formula in the sheet at `current` of a
/// workbook whose sheets are called `sheets` and whose names are `names`; a name stands for the
/// cells its expression reads. The same rectangle may be listed more than once.
#[must_use]
pub fn precedents(
    expression: &Expr,
    sheets: &[&str],
    current: usize,
    names: &[Defined],
) -> Vec<Resolved> {
    reads(expression, sheets, current, names).0
}

/// The rectangles of cells that `expression` reads, as [`precedents`] lists them, and whether it
/// calls a function that is calculated again on every load, directly or through the names it
/// reads.
#[must_use]
pub fn reads(
    expression: &Expr,
    sheets: &[&str],
    current: usize,
    names: &[Defined],
) -> (Vec<Resolved>, bool) {
    let mut found = Vec::new();
    let mut walk = Walk {
        sheets,
        current,
        names,
        expanding: Vec::new(),
        bound: Vec::new(),
        volatile: false,
        hidden: false,
        found: &mut found,
    };
    walk.expression(expression);
    let volatile = walk.volatile;
    (found, volatile)
}

/// Whether `expression`, directly or through the names it reads, calls `SUBTOTAL` with a code that
/// leaves out the hidden rows (101 to 111) or `AGGREGATE` with an option that does (1, 3, 5 and 7),
/// so that the rows being hidden or shown changes its result. A code or an option that is not a
/// number written in the call is taken as one that leaves them out, since the cell it comes from
/// can hold any of them.
#[must_use]
pub fn reads_hidden_rows(
    expression: &Expr,
    sheets: &[&str],
    current: usize,
    names: &[Defined],
) -> bool {
    let mut found = Vec::new();
    let mut walk = Walk {
        sheets,
        current,
        names,
        expanding: Vec::new(),
        bound: Vec::new(),
        volatile: false,
        hidden: false,
        found: &mut found,
    };
    walk.expression(expression);
    walk.hidden
}

/// Whether the call `name(arguments)` has a result that depends on which rows are hidden.
fn leaves_out_hidden_rows(name: &str, arguments: &[crate::ast::Argument]) -> bool {
    let (place, leaves): (usize, fn(f64) -> bool) = match name {
        "SUBTOTAL" => (0, |code| (101.0..112.0).contains(&code)),
        "AGGREGATE" => (1, |option| matches!(option, 1.0 | 3.0 | 5.0 | 7.0)),
        _ => return false,
    };
    arguments
        .get(place)
        .is_none_or(|argument| match &argument.value.kind {
            Kind::Number(number) => leaves(number.trunc()),
            _ => true,
        })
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
        Kind::Binary { left, right, .. } => calls_any(left, wanted) || calls_any(right, wanted),
        Kind::Array(rows, _) => rows
            .iter()
            .flatten()
            .any(|(item, _)| calls_any(item, wanted)),
        Kind::Number(_)
        | Kind::Text(_)
        | Kind::Boolean(_)
        | Kind::Error(_)
        | Kind::Reference(_)
        | Kind::ReferenceError
        | Kind::Name { .. }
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

struct Walk<'a> {
    sheets: &'a [&'a str],
    current: usize,
    names: &'a [Defined],
    /// The names being expanded, which stops a name that refers to itself.
    expanding: Vec<usize>,
    /// The names that a `LET` binds around the part being read, which are not names of the
    /// workbook.
    bound: Vec<String>,
    /// Whether a function that is calculated again on every load was found.
    volatile: bool,
    /// Whether a call whose result depends on which rows are hidden was found.
    hidden: bool,
    found: &'a mut Vec<Resolved>,
}

impl Walk<'_> {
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
                self.hidden |= matches!(function, Function::Known(name) if leaves_out_hidden_rows(name, arguments));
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
                    if !(by_position && matches!(argument.value.kind, Kind::Reference(_))) {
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
            Kind::Binary { left, right, .. } => {
                self.expression(left);
                self.expression(right);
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
            | Kind::ReferenceError
            | Kind::Missing => {}
        }
    }

    fn name(&mut self, text: &str) {
        if self.bound.iter().any(|bound| bound == text) {
            return;
        }
        let defined: Vec<(&str, Option<usize>)> = self
            .names
            .iter()
            .map(|name| (name.name.as_str(), name.scope))
            .collect();
        let Some(found) = find_name(text, self.current, &defined) else {
            return;
        };
        if self.expanding.contains(&found) {
            return;
        }
        self.expanding.push(found);
        let body = self.names[found].expression.clone();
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

    fn read(text: &str) -> Expr {
        parse(text, Dialect::Ooxml, Context::default()).expect("a formula")
    }

    #[test]
    fn a_formula_reads_the_cells_it_names_and_those_its_names_stand_for() {
        let names = [Defined {
            name: "Total".to_owned(),
            scope: None,
            expression: read("S2!$B$1:$B$3"),
        }];
        let context = Context { names: &["Total"] };
        let expression = parse("SUM(A1:A2)+Total", Dialect::Ooxml, context).expect("a formula");
        let found = precedents(&expression, &["S1", "S2"], 0, &names);
        assert_eq!(found.len(), 2);
        assert_eq!(found[0].sheets, (0, 0));
        assert_eq!(found[0].rows, (0, 1));
        assert_eq!(found[1].sheets, (1, 1));
        assert_eq!(found[1].columns, (1, 1));
    }

    #[test]
    fn the_position_of_a_reference_is_not_a_cell_that_is_read() {
        let expression = read("ROW(A1:A3)+COLUMN(B2)+SUM(C1)+ROWS(D1:D2)");
        let found = precedents(&expression, &["S1"], 0, &[]);
        assert_eq!(found.len(), 1);
        assert_eq!(found[0].columns, (2, 2));
    }

    #[test]
    fn the_names_of_a_let_are_not_names_of_the_workbook() {
        let names = [Defined {
            name: "x".to_owned(),
            scope: None,
            expression: read("B5"),
        }];
        let context = Context { names: &["x"] };
        let expression = parse("_xlfn.LET(x,A1,x+1)", Dialect::Ooxml, context).expect("a formula");
        let found = precedents(&expression, &["S1"], 0, &names);
        assert_eq!(found.len(), 1);
        assert_eq!(found[0].rows, (0, 0));
    }

    #[test]
    fn a_formula_depends_on_the_hidden_rows_when_a_code_or_an_option_may_leave_them_out() {
        let defined = [Defined {
            name: "Visible".to_owned(),
            scope: None,
            expression: read("SUBTOTAL(109,A1:A3)"),
        }];
        let depends = |text: &str| {
            let context = Context {
                names: &["Visible"],
            };
            let expression = parse(text, Dialect::Ooxml, context).expect("a formula");
            reads_hidden_rows(&expression, &["S1"], 0, &defined)
        };
        for text in [
            "SUBTOTAL(101,A1:A3)",
            "1+SUBTOTAL(111.9,A1:A3)",
            "SUBTOTAL(B1,A1:A3)",
            "_xlfn.AGGREGATE(9,1,A1:A3)",
            "_xlfn.AGGREGATE(9,7,A1:A3)",
            "_xlfn.AGGREGATE(9,B1,A1:A3)",
            "Visible+1",
        ] {
            assert!(depends(text), "{text}");
        }
        for text in [
            "SUBTOTAL(9,A1:A3)",
            "SUBTOTAL(100,A1:A3)",
            "SUBTOTAL(112,A1:A3)",
            "_xlfn.AGGREGATE(9,0,A1:A3)",
            "_xlfn.AGGREGATE(9,4,A1:A3)",
            "_xlfn.AGGREGATE(9,6,A1:A3)",
            "SUM(A1:A3)",
        ] {
            assert!(!depends(text), "{text}");
        }
    }

    #[test]
    fn a_formula_is_volatile_when_it_calls_a_volatile_function_or_reads_a_name_that_does() {
        let defined = [Defined {
            name: "Range".to_owned(),
            scope: None,
            expression: read("OFFSET(A1,0,0,3,1)"),
        }];
        let volatile = |text: &str| {
            let context = Context { names: &["Range"] };
            let expression = parse(text, Dialect::Ooxml, context).expect("a formula");
            reads(&expression, &["S1"], 0, &defined).1
        };
        for text in [
            "NOW()",
            "IF(A1,1,(TODAY()))",
            "{1,RAND()}",
            "-INDIRECT(\"A1\")",
            "SUM(Range)",
        ] {
            assert!(volatile(text), "{text}");
        }
        for text in ["SUM(A1:A3)", "IF(A1,1,2)", "_xludf.NOW()"] {
            assert!(!volatile(text), "{text}");
        }
    }
}
