//! The `FORECAST.ETS` functions calculate what the oracle calculated.

use std::error::Error as StdError;
use std::fs;

mod common;

const INPUTS: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/ets_inputs.txt"
);
const TABLE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/ets_observations.tsv"
);
const ETS_PARAMETER_OPTIMIZATION_DIFFERS: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/ets_parameter_optimization.txt"
);

#[test]
fn forecast_ets_functions_give_the_values_of_the_oracle() -> Result<(), Box<dyn StdError>> {
    // The forecasts of series with no season, the multiplicative ones, the intervals and the statistics, which come from another optimization of the parameters.
    let listed = [ETS_PARAMETER_OPTIMIZATION_DIFFERS]
        .iter()
        .map(fs::read_to_string)
        .collect::<Result<Vec<_>, _>>()?
        .join("\n");
    let known: Vec<&str> = listed.lines().collect();
    let found = common::differences(INPUTS, TABLE, &known, &[], &[], &[])?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}
