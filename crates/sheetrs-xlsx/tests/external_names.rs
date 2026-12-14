//! The names by which the office knows the documents that a workbook refers to.

use std::error::Error as StdError;
use std::fs;

const DATA: &str = concat!(env!("CARGO_MANIFEST_DIR"), "/../sheetrs-testkit/data");
const FOLDER: &str = "file:///home/cosmoscalibur/.cache/sheetrs-work/p2";

/// What the office gave each target in `external_name_observations.tsv` is what the reader names it,
/// for the folder that the office found the workbook in.
#[test]
fn the_names_of_external_documents_are_the_observed_ones() -> Result<(), Box<dyn StdError>> {
    let text = fs::read_to_string(format!("{DATA}/external_name_observations.tsv"))?;
    let mut checked = 0;
    for line in text.lines().filter(|line| !line.starts_with('#')) {
        let (target, name) = line.split_once('\t').ok_or("a target and a name")?;
        let found =
            sheetrs_io::external_document_in(&sheetrs_io::external_document_name(target), FOLDER);
        assert_eq!(found, name, "{target}");
        checked += 1;
    }
    assert!(checked >= 30, "{checked}");
    Ok(())
}
