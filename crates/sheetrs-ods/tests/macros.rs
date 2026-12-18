//! The security warning of a package that holds Basic code.

use std::error::Error as StdError;

use sheetrs_core::{MACRO_WARNING, MacroKind};

mod common;
use common::{content_xml, document, package_with};

fn basic(library: &str, module: &str) -> Vec<(String, String)> {
    vec![
        (
            "Basic/script-lc.xml".to_owned(),
            format!(
                r#"<?xml version="1.0" encoding="UTF-8"?><library:libraries xmlns:library="http://openoffice.org/2000/library"><library:library library:name="{library}" library:link="false"/></library:libraries>"#
            ),
        ),
        (
            format!("Basic/{library}/script-lb.xml"),
            format!(
                r#"<?xml version="1.0" encoding="UTF-8"?><library:library xmlns:library="http://openoffice.org/2000/library" library:name="{library}"><library:element library:name="{module}"/></library:library>"#
            ),
        ),
        (
            format!("Basic/{library}/{module}.xml"),
            format!(
                r#"<?xml version="1.0" encoding="UTF-8"?><script:module xmlns:script="http://openoffice.org/2000/script" script:name="{module}" script:language="StarBasic">Sub Main
End Sub
</script:module>"#
            ),
        ),
    ]
}

fn workbook_with_basic_code() -> Result<sheetrs_core::Workbook, Box<dyn StdError>> {
    let content = content_xml("", "", "");
    Ok(sheetrs_ods::read(package_with(
        &content,
        &basic("Standard", "Module1"),
    )?)?)
}

#[test]
fn a_workbook_with_basic_code_lists_its_module() -> Result<(), Box<dyn StdError>> {
    let with = workbook_with_basic_code()?;
    assert_eq!(with.macro_modules().len(), 1);
    assert_eq!(with.macro_modules()[0].kind, MacroKind::Basic);
    Ok(())
}

#[test]
fn a_workbook_with_basic_code_gives_a_security_warning() -> Result<(), Box<dyn StdError>> {
    assert_eq!(
        workbook_with_basic_code()?.security_warning(),
        Some(MACRO_WARNING)
    );
    Ok(())
}

#[test]
fn a_workbook_without_basic_code_gives_no_security_warning() -> Result<(), Box<dyn StdError>> {
    let plain = document("", r#"<table:table table:name="S1"/>"#);
    let without = sheetrs_ods::read(package_with(&plain, &[])?)?;
    assert_eq!(without.security_warning(), None);
    Ok(())
}
