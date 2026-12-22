# Chained edits (`Book`)

A `Book` holds a workbook and the operations that wait to run on it. Each method adds operations and
returns the book, so the edits of a workbook read as one chain; `Book::apply` runs them as
[`execute_with`](planner.md) does and gives the workbook back.

```rust
let edited = Book::new(workbook)
    .select((Search::containing("total"), "calc!H"))
    .to_values()
    .select("inputs")
    .to_values()
    .delete_columns("calc!H")
    .select("data!5")
    .hide()
    .apply(Clock::Local)?;
```

## Addresses

| Address | What it names |
| --- | --- |
| `Sheet!A1`, `Sheet!A1:C3` | Cells. |
| `Sheet!H`, `Sheet!B:D` | Whole columns: up to three letters that name a column of the sheet. |
| `Sheet!5`, `Sheet!2:4` | Whole rows. |
| `Sheet!totals` | A name of that sheet. |
| `inputs` | A name of the workbook. |

A sheet name that holds `!` or `'` is written between `'`, with each `'` twice.

## Behaviour

| Behaviour | Test |
| --- | --- |
| The operations run in the order the chain asked for them, when `apply` is called. | `a_chain_runs_its_operations_in_order`, `a_chain_copies_a_name_and_pastes_it`, `the_waiting_operations_are_those_the_chain_asked_for` in `sheetrs-ops` |
| An address that cannot be read is `Error::InvalidAddress`, which `apply` gives before anything runs. | `an_address_writes_a_reference_of_each_kind`, `an_address_that_writes_nothing_is_refused`, `a_bad_address_stops_the_chain_before_it_changes_anything` in `sheetrs-ops` |
| A `Book` has a clipboard of its own; `with_clipboard` shares one between books. | |

The result is a `Workbook`, which the writers of `sheetrs-xlsx` and `sheetrs-ods` save.
