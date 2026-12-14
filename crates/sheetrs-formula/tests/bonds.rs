//! The functions on securities and on the depreciation of assets calculate what the oracle calculated.

use std::error::Error as StdError;
use std::fs;

mod common;

const INPUTS: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/bonds_inputs.txt"
);
const TABLE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/bonds_observations.tsv"
);
/// The iteration for a yield stops elsewhere than the oracle's.
const YIELD_ITERATION_STOPS_ELSEWHERE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/bonds_yield_iteration.txt"
);
/// The sums of a duration add in another order than the oracle's.
const DURATION_SUMS_IN_ANOTHER_ORDER: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/bonds_duration_sum_order.txt"
);
/// The oracle takes odd limits of a treasury bill, which leave a window of days in error.
const TREASURY_BILL_WINDOW_OF_DAYS: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/bonds_treasury_bill_window.txt"
);
/// An asset whose salvage is its cost.
const SALVAGE_EQUAL_TO_COST: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/bonds_salvage_equal_to_cost.txt"
);

#[test]
fn security_and_depreciation_functions_give_the_values_of_the_oracle()
-> Result<(), Box<dyn StdError>> {
    let listed = [
        YIELD_ITERATION_STOPS_ELSEWHERE,
        DURATION_SUMS_IN_ANOTHER_ORDER,
        TREASURY_BILL_WINDOW_OF_DAYS,
        SALVAGE_EQUAL_TO_COST,
    ]
    .iter()
    .map(fs::read_to_string)
    .collect::<Result<Vec<_>, _>>()?
    .join("\n");
    let known: Vec<&str> = listed.lines().collect();
    let found = common::differences(INPUTS, TABLE, &known, &[], &[], &[])?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}
