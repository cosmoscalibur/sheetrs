//! Times `SUBTOTAL` on a sheet whose rows have many runs of attributes:
//! `subtotal_speed [calls] [runs]`.

use std::time::Instant;

use sheetrs_core::{Cell, CellPos, LineAttrs, LineVisibility, Size, Value, Workbook};
use sheetrs_formula::{Context, Dialect, Site, compile, parse};

fn main() -> Result<(), Box<dyn std::error::Error>> {
    let mut arguments = std::env::args().skip(1);
    let calls: u32 = arguments.next().map_or(Ok(20_000), |text| text.parse())?;
    let runs: u32 = arguments.next().map_or(Ok(5_000), |text| text.parse())?;
    let rows = runs * 2;
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    for row in 0..rows {
        sheet.set(
            CellPos { row, col: 0 },
            &Cell {
                value: Value::Number(f64::from(row)),
                formula: None,
                stale: false,
            },
        )?;
    }
    sheet.finish();
    // Every other row has a height of its own, so no two of its runs join.
    let sized = LineAttrs {
        size: Some(Size::Points(20.0)),
        custom: true,
        ..LineAttrs::default()
    };
    for row in (0..rows).step_by(2) {
        workbook.replace_row_attrs(0, row, row, &sized)?;
    }
    let hidden = LineAttrs {
        visibility: LineVisibility::Hidden,
        ..LineAttrs::default()
    };
    workbook.replace_row_attrs(0, 5, 6, &hidden)?;
    let expression = parse("SUBTOTAL(9,A1:A10)", Dialect::Ooxml, Context::default())
        .map_err(|e| e.to_string())?;
    let compiled = compile(&expression, &["S1"], 0);
    let site = Site {
        workbook: &workbook,
        sheet: 0,
        cell: CellPos { row: 0, col: 3 },
        now: 46_000.5,
        resolver: None,
    };
    let started = Instant::now();
    let mut value = Value::Empty;
    for _ in 0..calls {
        value = compiled.evaluate(&site);
    }
    println!(
        "{:?} for {calls} calls over {runs} runs of rows, {value:?}",
        started.elapsed()
    );
    Ok(())
}
