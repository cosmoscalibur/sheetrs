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
