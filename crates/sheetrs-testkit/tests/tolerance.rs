//! The table of approved numeric exceptions is well formed.

use std::fs;

use sheetrs_testkit::tolerance::{self, rows};

#[test]
fn tolerance_cases_exist_in_tables() -> Result<(), Box<dyn std::error::Error>> {
    let mut inputs = Vec::new();
    for entry in fs::read_dir(concat!(env!("CARGO_MANIFEST_DIR"), "/data"))? {
        let path = entry?.path();
        let is_inputs = path
            .file_name()
            .and_then(|name| name.to_str())
            .is_some_and(|name| name.ends_with("_inputs.txt"));
        if is_inputs {
            inputs.extend(fs::read_to_string(path)?.lines().map(str::to_owned));
        }
    }
    for row in rows() {
        assert!(
            inputs.contains(&row.case),
            "{}: the case {:?} is in no table of inputs",
            row.function,
            row.case
        );
        assert!(
            row.ulps > 0,
            "{}: a row of 0 units is no exception",
            row.function
        );
        assert!(
            tolerance::allowed(&row.case) == row.ulps || !row.open,
            "{}: the cap of the case is not the one of its row",
            row.function
        );
        assert!(
            row.open || tolerance::allowed(&row.case) >= row.ulps,
            "{}: the case does not call the function",
            row.function
        );
    }
    Ok(())
}
