# Chained edits (`Book`)

A `Book` holds a workbook and the operations that wait to run on it. Each method adds operations and
returns the book, so the edits of a workbook read as one chain; `Book::apply` runs them as
[`execute`](planner.md) does and gives the workbook back, with the `Stats` of the run.

`select` points at what the next method acts on: `to_values`, `replace`, `clear`, `delete`,
`insert`, `hide`, `show`, `copy`, `cut`, `paste` and `paste_special`. The book itself has the
operations that need no selection: `delete_rows`, `delete_columns`, `insert_rows`, `insert_columns`,
`add_sheet`, `delete_sheet`, `hide_sheet`, `show_sheet`, `rename_sheet`, `duplicate_sheet`, `move_sheet`, `add_name`,
`rename_name`, `calculate` and `calculate_all`.

```rust
let (edited, stats) = Book::new(workbook)
    .select(("calc!H", Search::containing("total")))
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
| The sheets and the defined names are acted on from the book; `add_name` and `rename_name` read their address as that of a name (`data!tax`), and a text that is not a valid name is `Error::InvalidName`. | `a_chain_acts_on_sheets_and_names`, `a_chain_refuses_an_address_of_cells_as_a_name` in `sheetrs-ops` |
| An address that cannot be read is `Error::InvalidAddress`, which `apply` gives before anything runs. | `an_address_writes_a_reference_of_each_kind`, `an_address_that_writes_nothing_is_refused`, `a_bad_address_stops_the_chain_before_it_changes_anything` in `sheetrs-ops` |
| A `Book` has a clipboard of its own; `with_clipboard` shares one between books. | |

The result is a `Workbook`, which the writers of `sheetrs-xlsx` and `sheetrs-ods` save.
