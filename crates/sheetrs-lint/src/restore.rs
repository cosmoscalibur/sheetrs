//! The text that `LibreOffice` reads in place of a formula that the model does not read.

/// The text of a formula with the parentheses that it leaves open closed at its end, as `LibreOffice` closes them
/// when it loads the formula (`=SUM(A1:A3` is `=SUM(A1:A3)` and calculates), or `None` when `LibreOffice` keeps
/// the text as an error: no parenthesis is left open, one is closed that was not open (`=A1)`), or what comes
/// before the closing ones is an operator, a separator or a bare parenthesis, which stay without an operand once
/// closed (`=ROUND(A1+` is `=ROUND(A1+)` and `Err:511`). What is inside quotes and square brackets is not counted,
/// and the white space at the end is dropped.
#[must_use]
pub fn restore_formula(text: &str) -> Option<String> {
    let mut depth = 0_usize;
    let mut chars = text.chars().peekable();
    let mut square = 0_usize;
    while let Some(character) = chars.next() {
        match character {
            quote @ ('"' | '\'') if square == 0 => {
                // A doubled quote inside the text is one quote of it.
                while let Some(inner) = chars.next() {
                    if inner == quote && chars.next_if_eq(&quote).is_none() {
                        break;
                    }
                }
            }
            '[' => square += 1,
            ']' => square = square.checked_sub(1)?,
            '(' if square == 0 => depth += 1,
            ')' if square == 0 => depth = depth.checked_sub(1)?,
            _ => {}
        }
    }
    if depth == 0 {
        return None;
    }
    let body = text.trim_end();
    let mut before = body.chars().rev();
    match before.next()? {
        '+' | '-' | '*' | '/' | '^' | '&' | '=' | '<' | '>' | ':' | ',' | ';' => return None,
        '(' if !before
            .next()
            .is_some_and(|name| name.is_alphanumeric() || name == '_' || name == '.') =>
        {
            return None;
        }
        _ => {}
    }
    Some(format!("{body}{}", ")".repeat(depth)))
}

#[cfg(test)]
mod tests {
    use super::restore_formula;

    #[test]
    fn open_parentheses_are_closed_at_the_end() {
        for (text, restored) in [
            ("=SUM(A20:A22", "=SUM(A20:A22)"),
            ("=(A20+A21", "=(A20+A21)"),
            ("=SUM(A20,(A21+A22", "=SUM(A20,(A21+A22))"),
            ("=IF(A20>0,\"a(\",A21", "=IF(A20>0,\"a(\",A21)"),
            ("=SUM(", "=SUM()"),
            ("=SUM([.A20:.A22]", "=SUM([.A20:.A22])"),
            ("=SUM(A20:A22,)+(1 ", "=SUM(A20:A22,)+(1)"),
            ("=NOSUCHFUNC(A20", "=NOSUCHFUNC(A20)"),
            ("=SUM(A1%", "=SUM(A1%)"),
        ] {
            assert_eq!(restore_formula(text).as_deref(), Some(restored), "{text}");
        }
    }

    #[test]
    fn what_stays_an_error_once_closed_has_no_restored_text() {
        for text in [
            "=A20+",
            "=A20))",
            "=SUM(A20:A22))",
            "=A20+A21)",
            "=ROUND(A20+",
            "=SUM(A20:A22,",
            "=(",
            "=)",
            "=SUM(A1)",
            "=\"(\"",
            "=Table1[(]",
            "=SUM(1)]",
        ] {
            assert_eq!(restore_formula(text), None, "{text}");
        }
    }
}
