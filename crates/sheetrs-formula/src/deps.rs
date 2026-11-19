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
    let mut found = Vec::new();
    let mut walk = Walk {
        sheets,
        current,
        names,
        expanding: Vec::new(),
        bound: Vec::new(),
        found: &mut found,
    };
    walk.expression(expression);
    found
}

struct Walk<'a> {
    sheets: &'a [&'a str],
    current: usize,
    names: &'a [Defined],
    /// The names being expanded, which stops a name that refers to itself.
    expanding: Vec<usize>,
    /// The names that a `LET` binds around the part being read, which are not names of the
    /// workbook.
    bound: Vec<String>,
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
}
