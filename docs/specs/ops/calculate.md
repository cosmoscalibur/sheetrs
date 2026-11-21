# Calculate

`Operation::Calculate` and `Operation::CalculateAll` of `sheetrs-ops`, with the moment that
`TODAY` and `NOW` give.

## Observations

| Behaviour | Test |
| --- | --- |
| Calculate refreshes the formulas that are stale and leaves the other cached results as they are, as `calculate()` does in the oracle; the volatile formulas and those that read them are calculated by the same function and not compared here. | `calculate_refreshes_what_is_stale_and_calculate_all_refreshes_everything` in `sheetrs-ops` |
| Calculate All refreshes every formula, as `calculateAll()` does, so a cache that no operation touched is brought up to date. | same |

## Open defects

| Defect | Closes in | Why it waits |
| --- | --- | --- |
| The difference between the two was measured in the oracle for XLSX with stale caches and with the operations of the plan; no oracle test compares the two operations with it. | M3 | The bench needs a stale workbook built by the case. |
