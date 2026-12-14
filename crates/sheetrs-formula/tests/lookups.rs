//! The functions that look a value up in a list calculate what the oracle calculated.

use std::error::Error as StdError;

mod common;

const INPUTS: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/lookups_inputs.txt"
);
const TABLE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/lookups_observations.tsv"
);

/// The inputs whose text in ODS is not read again as the same: the office writes the empty item of `{}` as
/// `#N/A`, which is an error item when it is read.
const EMPTY_ARRAY_ITEM_AS_ERROR_IN_ODS: &[&str] = &["LOOKUP(2,{})", "COLUMNS(LOOKUP(2,{}))"];

#[test]
fn functions_that_look_a_value_up_in_a_list_give_the_values_of_the_oracle()
-> Result<(), Box<dyn StdError>> {
    let found = common::differences(
        INPUTS,
        TABLE,
        &[],
        &[],
        &[],
        EMPTY_ARRAY_ITEM_AS_ERROR_IN_ODS,
    )?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}
