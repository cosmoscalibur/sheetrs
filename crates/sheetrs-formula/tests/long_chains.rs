use sheetrs_formula::{Context, Dialect, parse, print, unreadable_error};

/// The office reads in a formula up to 8191 tokens, and up to 255 arguments in a call.
#[test]
fn a_formula_with_more_tokens_than_the_office_reads_is_err_512() {
    let fits = format!("1{}", "+1".repeat(4095));
    assert!(parse(&fits, Dialect::Ooxml, Context::default()).is_ok());
    for text in [
        format!("1{}", "+1".repeat(4096)),
        format!("{}1", "-".repeat(8191)),
        format!("1{}", "%".repeat(8191)),
        format!("1{}", " +1".repeat(2731)),
        format!("1{}", "+TRUE".repeat(2048)),
        format!("SUM({}1)", "1,".repeat(255)),
    ] {
        assert!(parse(&text, Dialect::Ooxml, Context::default()).is_err());
        assert_eq!(unreadable_error(&text, Dialect::Ooxml), Some("Err:512"));
    }
}

/// An inline array is one token once it is closed, and its items have to fit while it is read.
#[test]
fn an_inline_array_is_one_token_once_closed() {
    let items = |count: usize| format!("{{{}1}}", "1,".repeat(count - 1));
    let fits = format!("SUM({})+SUM({})", items(3000), items(3000));
    assert!(parse(&fits, Dialect::Ooxml, Context::default()).is_ok());
    let open = |count: usize| format!("1{}+SUM({})", "+1".repeat(2000), items(count));
    assert!(parse(&open(2093), Dialect::Ooxml, Context::default()).is_ok());
    assert_eq!(
        unreadable_error(&open(2095), Dialect::Ooxml),
        Some("Err:512")
    );
}

#[test]
fn a_space_after_an_array_does_not_count_while_the_array_is_read() {
    let text = format!("SUM({{{}1}})+SUM (1)", "1,".repeat(4093));
    assert!(parse(&text, Dialect::Ooxml, Context::default()).is_ok());
}

#[test]
fn a_space_before_the_parenthesis_of_a_call_is_a_token() {
    // 5 tokens for the call, 8186 for the steps and 1 for the percent sign.
    let spaced = format!("SUM (1)%{}", "+1".repeat(4093));
    assert_eq!(unreadable_error(&spaced, Dialect::Ooxml), Some("Err:512"));
}

#[test]
fn a_formula_too_long_that_ends_in_an_operator_is_err_512() {
    for dangling in [
        format!("1{}+", "+1".repeat(4095)),
        format!("SUM(1{}+", "+1".repeat(4096)),
    ] {
        assert_eq!(unreadable_error(&dangling, Dialect::Ooxml), Some("Err:512"));
    }
}

#[test]
fn arrays_nested_past_what_is_read_are_err_533() {
    let nested = format!("SUM({}1{})", "{".repeat(200), "}".repeat(200));
    assert_eq!(unreadable_error(&nested, Dialect::Ooxml), Some("Err:533"));
}

/// The longest chains are read and written back as they were, on the stack of a test thread.
#[test]
fn the_longest_chains_are_written_as_they_were_read() -> Result<(), sheetrs_formula::Error> {
    for text in [
        format!("1{}", "+1".repeat(4095)),
        format!("{}1", "-".repeat(8190)),
        format!("1{}", "%".repeat(8190)),
        format!("1{}", "&1".repeat(4095)),
    ] {
        let expression = parse(&text, Dialect::Ooxml, Context::default())?;
        assert_eq!(print(&expression, Dialect::Ooxml), text);
    }
    Ok(())
}
