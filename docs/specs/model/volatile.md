# Volatile functions

`NOW`, `TODAY`, `RAND`, `RANDBETWEEN`, `RANDARRAY`, `INFO` and `CELL("filename")` read what is outside the document. They
work in two modes.

- `replicate` (nothing set): they read the system as the oracle does, which is Linux in every platform of the engine
  (it emulates `LibreOffice` on Linux): `INFO("system")` is `LINUX`, `INFO("osversion")` is `linux` and
  `INFO("release")` is the version of the crate. The oracle is not compared by value, only by what it gives: a number in
  `[0, 1)` for `RAND`, a whole number between the limits for `RANDBETWEEN`, an array of the size asked for `RANDARRAY` and
  a text for `INFO("system")`, `INFO("osversion")` and `INFO("release")` (the oracle writes the first two numbers of
  its kernel, `Linux 7.2`, and the hash of its build).
- `injected` (a value set in `Environment`, with `Workbook::set_environment`, and the moment in the `Clock` of the calculation):
  the numbers of the random functions depend on the seed, the sheet, the cell and the count of calls in the cell and on
  nothing else, so they are the same each time and in any order of calculation, and the values of `INFO` and the
  location of the document that `CELL("filename")` writes (`'file:///dir/book.xlsx'#$Sheet`, as the oracle writes it) are the ones
  given. The generator is splitmix64, pure and safe; it is not the generator of the oracle, whose seed is not reachable.
  `INFO("directory")` is `#N/A` until it is given.

| Behaviour | Test |
| --- | --- |
| The oracle gives the types and ranges of `replicate`. | `replicate_types_ranges` in `sheetrs-formula` |
| With a seed, a cell gives the same numbers each time, another cell and another seed give others, `RANDBETWEEN` stays between its limits and `RANDARRAY` fills its size. | `injected_seed_repeats` in `sheetrs-formula` |
| `INFO` and `CELL("filename")` give what the workbook says. | `injected_system_values` in `sheetrs-formula` |

## Open defects

| Defect | Stage | Depends on | Why it is open |
| --- | --- | --- | --- |
| `replicate` of `CELL("filename")` is empty: the engine does not know where the document was read from until the caller sets it. | Volatile functions | the formula engine (M2) | The readers take a stream, not a path. |

## Deliberate differences

| Difference | Reason |
| --- | --- |
| The generator of the oracle with a given seed is not reproduced. | `LibreOffice` does not take a seed through its public interface, so there is nothing to measure against. |
