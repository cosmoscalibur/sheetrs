//! Rewriting the references and names of a formula one by one.

use crate::ast::{Argument, Expr, Kind};

/// The expression `expression` with each reference and each name that `rewrite` returns a kind
/// for replaced by it; the ones it returns `None` for stay as they are.
///
/// # Errors
///
/// The first error that `rewrite` returns.
pub fn map_leaves<E>(
    expression: &Expr,
    rewrite: &mut impl FnMut(&Kind) -> Result<Option<Kind>, E>,
) -> Result<Expr, E> {
    Ok(Expr {
        before: expression.before.clone(),
        kind: kind(&expression.kind, rewrite)?,
    })
}

/// Calls `visit` with every node of `expression`, the node before its parts.
pub fn visit(expression: &Expr, visit: &mut impl FnMut(&Kind)) {
    visit(&expression.kind);
    match &expression.kind {
        Kind::Call { arguments, .. } => {
            for argument in arguments {
                self::visit(&argument.value, visit);
            }
        }
        Kind::Unary(_, operand) | Kind::Percent(operand, _) | Kind::Group(operand, _) => {
            self::visit(operand, visit);
        }
        Kind::Chain { first, links } => {
            self::visit(first, visit);
            for link in links {
                self::visit(&link.operand, visit);
            }
        }
        Kind::Array(items, _) => {
            for (item, _) in items.iter().flatten() {
                self::visit(item, visit);
            }
        }
        _ => {}
    }
}

fn boxed<E>(
    expression: &Expr,
    rewrite: &mut impl FnMut(&Kind) -> Result<Option<Kind>, E>,
) -> Result<Box<Expr>, E> {
    map_leaves(expression, rewrite).map(Box::new)
}

fn kind<E>(
    kind_of: &Kind,
    rewrite: &mut impl FnMut(&Kind) -> Result<Option<Kind>, E>,
) -> Result<Kind, E> {
    Ok(match kind_of {
        Kind::Reference(_) | Kind::TableReference { .. } | Kind::Name { .. } => {
            rewrite(kind_of)?.unwrap_or_else(|| kind_of.clone())
        }
        Kind::Call {
            function,
            arguments,
            close_before,
            spaced,
        } => Kind::Call {
            function: function.clone(),
            arguments: arguments
                .iter()
                .map(|argument| {
                    Ok(Argument {
                        value: map_leaves(&argument.value, rewrite)?,
                        separator_before: argument.separator_before.clone(),
                    })
                })
                .collect::<Result<_, E>>()?,
            close_before: close_before.clone(),
            spaced: *spaced,
        },
        Kind::Unary(signs, operand) => Kind::Unary(signs.clone(), boxed(operand, rewrite)?),
        Kind::Percent(operand, signs) => Kind::Percent(boxed(operand, rewrite)?, signs.clone()),
        Kind::Chain { first, links } => Kind::Chain {
            first: boxed(first, rewrite)?,
            links: links
                .iter()
                .map(|link| Ok(link.with_operand(map_leaves(&link.operand, rewrite)?)))
                .collect::<Result<_, E>>()?,
        },
        Kind::Group(inner, close_before) => {
            Kind::Group(boxed(inner, rewrite)?, close_before.clone())
        }
        Kind::Array(items, close_before) => Kind::Array(
            items
                .iter()
                .map(|row| {
                    row.iter()
                        .map(|(item, before)| Ok((map_leaves(item, rewrite)?, before.clone())))
                        .collect::<Result<_, E>>()
                })
                .collect::<Result<_, E>>()?,
            close_before.clone(),
        ),
        other => other.clone(),
    })
}

#[cfg(test)]
mod tests {
    use super::{map_leaves, visit};
    use crate::ast::Kind;
    use crate::{Context, Dialect, parse, print};

    #[test]
    fn visit_reaches_every_node_with_its_parts_after_the_node() -> Result<(), crate::Error> {
        let expression = parse("SUM(A1,{1;2})+(B1)", Dialect::Ooxml, Context::default())?;
        let mut seen = Vec::new();
        visit(&expression, &mut |kind| {
            seen.push(match kind {
                Kind::Chain { .. } => "chain",
                Kind::Call { .. } => "call",
                Kind::Reference(_) => "reference",
                Kind::Array(..) => "array",
                Kind::Number(_) => "number",
                Kind::Group(..) => "group",
                _ => "other",
            });
        });
        assert_eq!(
            seen,
            [
                "chain",
                "call",
                "reference",
                "array",
                "number",
                "number",
                "group",
                "reference"
            ]
        );
        Ok(())
    }

    fn formula() -> Result<crate::ast::Expr, crate::Error> {
        parse(
            "SUM(A1:A3,Total)+{1,2}+B1",
            Dialect::Ooxml,
            Context {
                names: &["Total"],
                sheets: None,
            },
        )
    }

    #[test]
    fn a_walk_that_replaces_no_leaf_gives_the_same_formula() -> Result<(), crate::Error> {
        let expression = formula()?;
        let mut seen = Vec::new();
        let same: Result<_, ()> = map_leaves(&expression, &mut |leaf| {
            seen.push(matches!(leaf, Kind::Name { .. }));
            Ok(None)
        });
        assert_eq!(same, Ok(expression.clone()));
        Ok(())
    }

    #[test]
    fn the_walk_offers_the_leaves_in_the_order_of_the_formula() -> Result<(), crate::Error> {
        let expression = formula()?;
        let mut seen = Vec::new();
        let _: Result<_, ()> = map_leaves(&expression, &mut |leaf| {
            seen.push(matches!(leaf, Kind::Name { .. }));
            Ok(None)
        });
        assert_eq!(seen, [false, true, false]);
        Ok(())
    }

    #[test]
    fn an_error_offered_by_the_leaves_stops_the_walk() -> Result<(), crate::Error> {
        let failed: Result<_, &str> = map_leaves(&formula()?, &mut |leaf| match leaf {
            Kind::Name { .. } => Err("a name"),
            _ => Ok(None),
        });
        assert_eq!(failed, Err("a name"));
        Ok(())
    }

    #[test]
    fn a_leaf_offered_back_replaces_the_one_in_the_formula() -> Result<(), crate::Error> {
        let replaced: Result<_, ()> = map_leaves(&formula()?, &mut |leaf| {
            Ok(matches!(leaf, Kind::Name { .. }).then_some(Kind::Number(7.0)))
        });
        assert_eq!(
            replaced.map(|done| print(&done, Dialect::Ooxml)),
            Ok("SUM(A1:A3,7)+{1,2}+B1".to_owned())
        );
        Ok(())
    }
}
