//! The cell styles of rows, written and read back.

#[test]
fn a_row_style_is_read_back_as_the_style_of_the_row() -> Result<(), Box<dyn std::error::Error>> {
    let mut workbook = sheetrs_core::Workbook::new();
    let percent = workbook.style_for(sheetrs_core::CellStyle::with_format("0%"));
    let mut builder = workbook.sheet_builder("S1");
    let attrs = sheetrs_core::LineAttrs {
        style: Some(percent),
        ..sheetrs_core::LineAttrs::default()
    };
    builder.set_row_run(1, 2000, &attrs);
    builder.finish();
    let mut bytes = std::io::Cursor::new(Vec::new());
    sheetrs_ods::write(&workbook, &mut bytes)?;
    bytes.set_position(0);
    let read = sheetrs_ods::read(bytes)?;
    let sheet = read.sheet("S1").ok_or("no sheet")?;
    assert_eq!(sheet.styled_cells().count(), 0);
    let styled: Vec<_> = sheet
        .row_attrs()
        .filter(|(.., attrs)| attrs.style.is_some())
        .map(|(first, last, _)| (first, last))
        .collect();
    assert_eq!(styled, vec![(1, 2000)]);
    Ok(())
}

#[test]
fn a_row_with_the_style_0_under_a_styled_column_keeps_it_in_xlsx()
-> Result<(), Box<dyn std::error::Error>> {
    let mut workbook = sheetrs_core::Workbook::new();
    let percent = workbook.style_for(sheetrs_core::CellStyle::with_format("0%"));
    let mut builder = workbook.sheet_builder("S1");
    let styled = |style| sheetrs_core::LineAttrs {
        style: Some(style),
        ..sheetrs_core::LineAttrs::default()
    };
    builder.set_column_attrs(0, 0, &styled(percent));
    builder.set_row_run(0, 0, &styled(0));
    builder.finish();
    let mut bytes = std::io::Cursor::new(Vec::new());
    sheetrs_xlsx::write(&workbook, &mut bytes)?;
    bytes.set_position(0);
    let read = sheetrs_xlsx::read(bytes)?;
    assert_eq!(
        read.number_format_of(0, sheetrs_core::CellPos { row: 0, col: 0 }),
        "General"
    );
    Ok(())
}
