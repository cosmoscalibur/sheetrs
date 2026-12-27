//! Changing the sheets that the references of a formula name.

use crate::ast::{Argument, Expr, Kind, Reference, Sheets};

/// The expression `expression` with the name of every sheet that a reference gives, one sheet or
/// the two ends of a run of sheets, replaced by what `rename` returns for it. A reference that
/// names no sheet is left as it is.
#[must_use]
pub fn map_sheets(expression: &Expr, rename: &mut impl FnMut(&str) -> String) -> Expr {
    Expr {
        before: expression.before.clone(),
        kind: kind(&expression.kind, rename),
    }
}

fn boxed(expression: &Expr, rename: &mut impl FnMut(&str) -> String) -> Box<Expr> {
    Box::new(map_sheets(expression, rename))
}

fn kind(kind_of: &Kind, rename: &mut impl FnMut(&str) -> String) -> Kind {
    match kind_of {
        Kind::Reference(reference) => Kind::Reference(Reference {
            sheets: reference.sheets.as_ref().map(|sheets| Sheets {
                first: rename(&sheets.first),
                last: sheets.last.as_deref().map(&mut *rename),
                repeated: sheets.repeated,
                first_relative: sheets.first_relative,
                last_relative: sheets.last_relative,
            }),
            area: reference.area,
        }),
        Kind::Call {
            function,
            arguments,
            close_before,
            spaced,
        } => Kind::Call {
            function: function.clone(),
            arguments: arguments
                .iter()
                .map(|argument| Argument {
                    value: map_sheets(&argument.value, rename),
                    separator_before: argument.separator_before.clone(),
                })
                .collect(),
            close_before: close_before.clone(),
            spaced: *spaced,
        },
        Kind::Unary(signs, operand) => Kind::Unary(signs.clone(), boxed(operand, rename)),
        Kind::Percent(operand, signs) => Kind::Percent(boxed(operand, rename), signs.clone()),
        Kind::Chain { first, links } => Kind::Chain {
            first: boxed(first, rename),
            links: links
                .iter()
                .map(|link| link.with_operand(map_sheets(&link.operand, rename)))
                .collect(),
        },
        Kind::Group(inner, close_before) => Kind::Group(boxed(inner, rename), close_before.clone()),
        Kind::Array(items, close_before) => Kind::Array(
            items
                .iter()
                .map(|row| {
                    row.iter()
                        .map(|(item, before)| (map_sheets(item, rename), before.clone()))
                        .collect()
                })
                .collect(),
            close_before.clone(),
        ),
        other => other.clone(),
    }
}

#[cfg(test)]
mod tests {
    use super::map_sheets;
    use crate::{Context, Dialect, parse, print};

    #[test]
    fn every_sheet_of_a_reference_is_renamed() -> Result<(), crate::Error> {
        let expression = parse(
            "SUM(S1!A1:A3,S1:S2!B1)+A1+Other!C1",
            Dialect::Ooxml,
            Context::default(),
        )?;
        let renamed = map_sheets(&expression, &mut |sheet| {
            if sheet == "S1" {
                "Copy".to_owned()
            } else {
                sheet.to_owned()
            }
        });
        assert_eq!(
            print(&renamed, Dialect::Ooxml),
            "SUM(Copy!A1:A3,'Copy:S2'!B1)+A1+Other!C1"
        );
        Ok(())
    }

    #[test]
    fn a_sheet_renamed_with_an_apostrophe_is_written_quoted_and_doubled() -> Result<(), crate::Error>
    {
        let expression = parse(
            "SUM(S1!A1:A3,S1:S2!B1)+A1+Other!C1",
            Dialect::Ooxml,
            Context::default(),
        )?;
        let apostrophe = map_sheets(&expression, &mut |sheet| {
            if sheet == "S1" {
                "O'Brien".to_owned()
            } else {
                sheet.to_owned()
            }
        });
        assert_eq!(
            print(&apostrophe, Dialect::Ooxml),
            "SUM('O''Brien'!A1:A3,'O''Brien:S2'!B1)+A1+Other!C1"
        );
        Ok(())
    }
}
