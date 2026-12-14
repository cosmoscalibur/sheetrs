//! The compiler: manifest, detection, pruning, the compiled form and the run.

mod common;
mod paths;

use common::{TestResult, at, formula, num, text, workbook};
use sheetrs_calc::{Clock, Options, recalculate};
use sheetrs_compile::{
    Data, Error, Manifest, Now, Offset, Program, RunOptions, Scalar, Values, artifact, compile,
    compile_at, decode, detect, encode, payload_of,
};
use sheetrs_core::{CellPos, DateSystem, Settings, Value, ValueRef, Workbook};

fn model() -> Result<Workbook, Box<dyn std::error::Error>> {
    workbook(
        &[
            (
                "Data",
                vec![
                    ("A1", num(10.0)),
                    ("A2", num(20.0)),
                    ("A3", num(30.5)),
                    ("B1", num(0.25)),
                    ("C1", text("a label")),
                    ("C2", text("another label")),
                    ("D5", num(99.0)),
                ],
            ),
            (
                "Calc",
                vec![
                    ("A1", formula("SUM(Data!A1:A3)")),
                    ("A2", formula("A1*Rate")),
                    ("A3", formula("IF(A2>20,\"high\",\"low\")")),
                    ("B1", formula("1/(A1-A1)")),
                    ("B2", num(7.0)),
                    ("B3", formula("B2*2")),
                ],
            ),
            (
                "Notes",
                vec![("A1", text("nothing here")), ("A2", num(5.0))],
            ),
        ],
        &[("Rate", "Data!$B$1")],
        &[("Calc", "D1", "D3", "Data!A1:A3*2")],
    )
}

fn clock() -> RunOptions {
    RunOptions {
        now: Some(Now::Serial(45_000.5)),
        seed: Some(1),
        all: false,
    }
}

/// The options of [`clock`] with every formula calculated.
fn clock_all() -> RunOptions {
    RunOptions {
        all: true,
        ..clock()
    }
}

fn scalar(values: &Values, name: &str) -> Option<Scalar> {
    values
        .0
        .iter()
        .find(|(key, _)| key == name)
        .and_then(|(_, data)| match data {
            Data::Cell(scalar) => Some(scalar.clone()),
            Data::Table(_) => None,
        })
}

fn table(values: &Values, name: &str) -> Option<Vec<Vec<Scalar>>> {
    values
        .0
        .iter()
        .find(|(key, _)| key == name)
        .and_then(|(_, data)| match data {
            Data::Table(rows) => Some(rows.clone()),
            Data::Cell(_) => None,
        })
}

fn number(value: f64) -> Scalar {
    Scalar::Number(value)
}

#[test]
fn detection_takes_formulas_as_outputs_and_constants_as_inputs() -> TestResult {
    let manifest = detect(&model()?)?;
    let outputs: Vec<&str> = manifest
        .outputs
        .iter()
        .map(|o| o.reference.as_str())
        .collect();
    assert!(outputs.contains(&"Calc!A1:A3"), "{outputs:?}");
    assert!(outputs.contains(&"Calc!B1"), "{outputs:?}");
    assert!(outputs.contains(&"Calc!B3"), "{outputs:?}");
    assert!(outputs.contains(&"Calc!D1:D3"), "{outputs:?}");
    let inputs: Vec<&str> = manifest
        .inputs
        .iter()
        .map(|i| i.reference.as_str())
        .collect();
    // The numbers that formulas read are inputs; labels and the cells nothing reads are not.
    assert!(inputs.contains(&"Data!A1:A3"), "{inputs:?}");
    assert!(inputs.contains(&"Data!B1"), "{inputs:?}");
    assert!(inputs.contains(&"Calc!B2"), "{inputs:?}");
    assert!(
        !inputs
            .iter()
            .any(|i| i.contains("C1") || i.contains("D5") || i.starts_with("Notes"))
    );
    Ok(())
}

/// A blank cell that a formula names by itself is an input; a blank cell inside a range is not.
/// When a formula reads cells that its text does not name, every constant is an input.
#[test]
fn detection_takes_a_blank_cell_named_alone_as_input_and_every_constant_when_reads_are_unknown()
-> TestResult {
    let book = workbook(
        &[(
            "S",
            vec![
                ("A1", formula("B1+SUM(C1:C3)")),
                ("C1", num(1.0)),
                ("C3", num(3.0)),
                ("E1", text("label")),
            ],
        )],
        &[],
        &[],
    )?;
    let inputs: Vec<String> = detect(&book)?
        .inputs
        .into_iter()
        .map(|input| input.reference)
        .collect();
    assert_eq!(inputs, ["S!B1:C1", "S!C3"]);
    let book = workbook(
        &[(
            "S",
            vec![
                ("A1", formula("INDIRECT(\"C\"&2)")),
                ("C2", num(2.0)),
                ("E1", text("label")),
            ],
        )],
        &[],
        &[],
    )?;
    let inputs: Vec<String> = detect(&book)?
        .inputs
        .into_iter()
        .map(|input| input.reference)
        .collect();
    assert_eq!(inputs, ["S!C2", "S!E1"]);
    Ok(())
}

#[test]
fn a_manifest_is_read_from_json_as_it_was_written() -> TestResult {
    let manifest = detect(&model()?)?;
    assert_eq!(
        Manifest::from_json(manifest.to_json()?.as_bytes())?,
        manifest
    );
    Ok(())
}

/// The offset of `minutes` east of UTC.
fn offset(minutes: i16) -> Now {
    Now::Offset(Offset::from_minutes(minutes).expect("under a day"))
}

/// The moment of `text`, as the clock of a workbook of the date system.
fn clock_of(text: &str, date_system: DateSystem) -> Result<Clock, Box<dyn std::error::Error>> {
    Ok(text.parse::<Now>()?.clock(date_system)?)
}

#[test]
fn now_reads_a_clock_an_offset_a_timestamp_or_a_serial() -> TestResult {
    let system = DateSystem::Date1900;
    assert_eq!("local".parse::<Now>()?, Now::Local);
    assert_eq!("utc".parse::<Now>()?, Now::Utc);
    assert_eq!("+05:30".parse::<Now>()?, offset(330));
    assert_eq!("-03:00".parse::<Now>()?, offset(-180));
    assert_eq!("+00:00".parse::<Now>()?, offset(0));
    assert_eq!("-00:00".parse::<Now>()?, offset(0));
    assert_eq!("+23:59".parse::<Now>()?, offset(1_439));
    assert_eq!("46000.5".parse::<Now>()?, Now::Serial(46_000.5));
    assert_eq!(clock_of("46000.5", system)?, Clock::Fixed(46_000.5));
    // 1970-01-01 is the serial 25569 of the 1900 system.
    assert_eq!(clock_of("1970-01-01", system)?, Clock::Fixed(25_569.0));
    assert_eq!(clock_of("2026-11-27", system)?, Clock::Fixed(46_353.0));
    assert_eq!(
        clock_of("1970-01-01T12:00:00", system)?,
        Clock::Fixed(25_569.5)
    );
    assert_eq!(
        clock_of("1970-01-01 12:00", system)?,
        Clock::Fixed(25_569.5)
    );
    Ok(())
}

/// The offset that a timestamp writes is not part of the moment: the date and the time that are written are the ones
/// that count.
#[test]
fn a_timestamp_is_the_date_and_time_it_writes_whatever_its_offset() -> TestResult {
    let system = DateSystem::Date1900;
    let written = clock_of("1970-01-01T07:00:00", system)?;
    assert_ne!(written, Clock::Fixed(25_569.5));
    for with_offset in [
        "1970-01-01T07:00:00-05:00",
        "1970-01-01T07:00:00+09:00",
        "1970-01-01T07:00:00Z",
        "1970-01-01 07:00:00+01:00",
    ] {
        assert_eq!(clock_of(with_offset, system)?, written, "{with_offset}");
    }
    Ok(())
}

/// A timestamp is a day of the date system of the workbook it is calculated in.
#[test]
fn a_timestamp_is_a_serial_of_the_date_system_of_the_workbook() -> TestResult {
    let (system_1900, system_1904) = (DateSystem::Date1900, DateSystem::Date1904);
    // The 1904 system counts from 1904-01-01, 1462 days after the zero of the 1900 system.
    assert_eq!(
        clock_of("1970-01-01T12:00", system_1904)?,
        Clock::Fixed(24_107.5)
    );
    assert_eq!(
        clock_of("1970-01-01T12:00", system_1900)?,
        Clock::Fixed(25_569.5)
    );
    // A serial is the one the workbook has, in either system.
    assert_eq!(clock_of("46000.5", system_1904)?, Clock::Fixed(46_000.5));
    Ok(())
}

/// The serial date that the timestamp `text` fixes in a workbook of `date_system`.
fn serial_of(text: &str, date_system: DateSystem) -> Result<f64, Box<dyn std::error::Error>> {
    match clock_of(text, date_system)? {
        Clock::Fixed(serial) => Ok(serial),
        other => Err(format!("{text}: {other:?}").into()),
    }
}

/// The fraction of a second of a timestamp is part of the time, before 1970 as well as after it.
#[test]
fn a_timestamp_keeps_the_fraction_of_a_second() -> TestResult {
    let system = DateSystem::Date1900;
    for (text, serial) in [
        ("1970-01-01T00:00:00.5", 25_569.0 + 0.5 / 86_400.0),
        ("1970-01-01T00:00:01.25", 25_569.0 + 1.25 / 86_400.0),
        ("1969-12-31T23:59:59.5", 25_569.0 - 0.5 / 86_400.0),
        ("1969-12-31T23:59:58.75", 25_569.0 - 1.25 / 86_400.0),
        ("1900-01-01T12:00:00.25", 2.5 + 0.25 / 86_400.0),
        ("1899-12-29T12:00:00.5", -0.5 + 0.5 / 86_400.0),
    ] {
        let got = serial_of(text, system)?;
        assert!((got - serial).abs() < 1e-11, "{text}: {got}, {serial}");
    }
    Ok(())
}

/// Leap days are days of the calendar of the date system: 1900 is not a leap year, 2000 is.
#[test]
fn a_timestamp_counts_the_leap_days() -> TestResult {
    let (system_1900, system_1904) = (DateSystem::Date1900, DateSystem::Date1904);
    for (text, system, serial) in [
        ("2024-02-29", system_1900, 45_351.0),
        ("2024-03-01", system_1900, 45_352.0),
        ("2000-02-29", system_1900, 36_585.0),
        ("1900-02-28", system_1900, 60.0),
        ("1900-03-01", system_1900, 61.0),
        ("1904-02-29", system_1904, 59.0),
        ("1904-03-01", system_1904, 60.0),
        ("2024-02-29", system_1904, 45_351.0 - 1_462.0),
    ] {
        assert_eq!(serial_of(text, system)?, serial, "{text} in {system:?}");
    }
    for bad in ["1900-02-29", "2023-02-29", "2100-02-29"] {
        assert!(
            matches!(bad.parse::<Now>(), Err(Error::Now(_))),
            "{bad} is accepted"
        );
    }
    Ok(())
}

/// A day before the zero of the date system is a negative serial, as `LibreOffice` counts it (`DATE(1899;12;29)` is
/// -1 in the 1900 system, and `DATE(1903;12;31)` is -1 in the 1904 one).
#[test]
fn a_timestamp_before_the_zero_of_the_date_system_is_a_negative_serial() -> TestResult {
    let (system_1900, system_1904) = (DateSystem::Date1900, DateSystem::Date1904);
    for (text, system, serial) in [
        ("1899-12-30", system_1900, 0.0),
        ("1899-12-29", system_1900, -1.0),
        ("1850-01-01", system_1900, -18_260.0),
        ("1904-01-01", system_1904, 0.0),
        ("1903-12-31", system_1904, -1.0),
        ("1900-03-01", system_1904, -1_401.0),
        ("1850-01-01", system_1904, -19_722.0),
    ] {
        assert_eq!(serial_of(text, system)?, serial, "{text} in {system:?}");
    }
    assert_eq!(
        serial_of("1903-12-31T18:00", system_1904)?,
        -1.0 + 0.75,
        "a time of a negative day is counted from the start of that day"
    );
    Ok(())
}

/// The `Z` that closes a timestamp is ignored with the rest of its offset, a date alone included.
#[test]
fn a_timestamp_may_end_in_z_with_or_without_a_time() -> TestResult {
    for good in [
        "2026-11-27Z",
        "2026-11-27z",
        "2026-11-27T00:00Z",
        "2026-11-27t00:00:00z",
    ] {
        assert_eq!(serial_of(good, DateSystem::Date1900)?, 46_353.0, "{good}");
    }
    Ok(())
}

#[test]
fn now_refuses_what_is_not_a_clock_an_offset_a_timestamp_or_a_serial() {
    for bad in [
        "",
        "x",
        "Local",
        "UTC",
        "NaN",
        "inf",
        "+5:30",
        "+24:00",
        "+05:60",
        "05:30",
        "2026-13-01",
        "2026-11-27T25:00",
        "UTC+1",
    ] {
        assert!(
            matches!(bad.parse::<Now>(), Err(Error::Now(_))),
            "{bad:?} is accepted"
        );
    }
}

/// The `now` of a manifest is written back by its value, as it is read.
#[test]
fn manifest_now_is_written_back_by_its_value() -> TestResult {
    for written in [
        r#""local""#,
        r#""utc""#,
        r#""+05:30""#,
        r#""2026-11-27T14:30:00""#,
        "46000.5",
    ] {
        let manifest =
            Manifest::from_json(format!(r#"{{"version": 2, "now": {written}}}"#).as_bytes())?;
        assert!(manifest.now.is_some(), "{written}");
        let json = manifest.to_json()?;
        assert_eq!(Manifest::from_json(json.as_bytes())?, manifest, "{written}");
        let value: serde_json::Value = serde_json::from_str(&json)?;
        assert_eq!(
            value["now"],
            serde_json::from_str::<serde_json::Value>(written)?
        );
    }
    assert_eq!(Manifest::from_json(br#"{"version": 2}"#)?.now, None);
    assert!(
        !Manifest::from_json(br#"{"version": 2}"#)?
            .to_json()?
            .contains("now")
    );
    Ok(())
}

/// What a manifest writes back is the canonical spelling of `now`, not the characters it was read from: a date alone has
/// its time, a timestamp loses the offset it wrote, and `-00:00` is `+00:00`.
#[test]
fn manifest_now_is_written_in_its_canonical_spelling() -> TestResult {
    for (read, written) in [
        (r#""2026-11-27""#, r#""2026-11-27T00:00:00""#),
        (r#""2026-11-27T14:30:00Z""#, r#""2026-11-27T14:30:00""#),
        (r#""2026-11-27 14:30-05:00""#, r#""2026-11-27T14:30:00""#),
        (r#""-00:00""#, r#""+00:00""#),
        ("46000", "46000.0"),
    ] {
        let manifest =
            Manifest::from_json(format!(r#"{{"version": 2, "now": {read}}}"#).as_bytes())?;
        let value: serde_json::Value = serde_json::from_str(&manifest.to_json()?)?;
        assert_eq!(
            value["now"],
            serde_json::from_str::<serde_json::Value>(written)?,
            "{read}"
        );
    }
    Ok(())
}

#[test]
fn manifest_refuses_a_now_that_does_not_read_and_the_clock_key() {
    for text in [
        r#"{"version": 2, "now": "noon"}"#,
        r#"{"version": 2, "now": "+25:00"}"#,
        r#"{"version": 2, "now": true}"#,
        r#"{"version": 2, "clock": "utc"}"#,
    ] {
        assert!(
            matches!(
                Manifest::from_json(text.as_bytes()),
                Err(Error::Manifest(_))
            ),
            "{text}"
        );
    }
}

/// A workbook whose only formula is `formula`, compiled with the manifest that declares `now` (nothing when `None`).
fn compiled_with(
    formula_text: &str,
    now: Option<&str>,
    given: Option<Now>,
) -> Result<sheetrs_compile::Payload, Box<dyn std::error::Error>> {
    let mut book = workbook(&[("S", vec![("A1", formula(formula_text))])], &[], &[])?;
    let declared = now.map_or_else(String::new, |now| format!(r#", "now": {now}"#));
    let manifest = Manifest::from_json(
        format!(r#"{{"version": 2, "outputs": [{{"ref": "S!A1"}}]{declared}}}"#).as_bytes(),
    )?;
    Ok(compile_at(&mut book, Some(&manifest), None, given)?.payload)
}

/// Nothing is resolved when compiling: the payload keeps the `now` it was given, and the one given to the compiler wins
/// over the one of the manifest.
#[test]
fn payload_keeps_the_now_it_was_given() -> TestResult {
    for (declared, expected) in [
        (None, None),
        (Some(r#""utc""#), Some(Now::Utc)),
        (Some(r#""-03:00""#), Some(offset(-180))),
        (Some("46000.5"), Some(Now::Serial(46_000.5))),
    ] {
        let payload = compiled_with("NOW()", declared, None)?;
        assert_eq!(Manifest::from_json(&payload.manifest)?.now, expected);
    }
    let stamped = compiled_with(
        "NOW()",
        Some(r#""utc""#),
        Some("2026-11-27T14:30:00".parse()?),
    )?;
    assert_eq!(
        Manifest::from_json(&stamped.manifest)?.now,
        Some("2026-11-27T14:30:00".parse()?)
    );
    Ok(())
}

/// The zone in which the runs of the compiled workbooks are made, 14 hours ahead of UTC with no daylight saving time.
#[cfg(not(target_family = "wasm"))]
const ZONE: &str = "Pacific/Kiritimati";

/// Runs the test `name` again in a process whose time zone is `ZONE`, and says whether this process is that one: a test
/// that depends on the zone goes on only in the process where it is.
#[cfg(not(target_family = "wasm"))]
fn in_the_zone(name: &str) -> Result<bool, Box<dyn std::error::Error>> {
    if std::env::var_os("SHEETRS_ZONE_CHILD").is_some() {
        return Ok(true);
    }
    let output = std::process::Command::new(std::env::current_exe()?)
        .args(["--exact", name])
        .env("TZ", ZONE)
        .env("SHEETRS_ZONE_CHILD", "1")
        .output()?;
    let stdout = String::from_utf8_lossy(&output.stdout);
    // The process that ran no test (the name changed) exits with success too.
    assert!(
        output.status.success() && stdout.contains("1 passed"),
        "{stdout}"
    );
    Ok(false)
}

/// The value of the only output of `payload`, run with `options`.
fn run_value(
    payload: &sheetrs_compile::Payload,
    options: &RunOptions,
) -> Result<f64, Box<dyn std::error::Error>> {
    let mut program = Program::load(payload)?;
    let values = program.run(&Values::default(), options)?;
    match scalar(&values, "S!A1") {
        Some(Scalar::Number(serial)) => Ok(serial),
        other => Err(format!("{other:?}").into()),
    }
}

/// The system time in UTC as a serial date of the 1900 system.
#[cfg(not(target_family = "wasm"))]
fn utc_now() -> Result<f64, Box<dyn std::error::Error>> {
    Ok(std::time::SystemTime::now()
        .duration_since(std::time::UNIX_EPOCH)?
        .as_secs_f64()
        / 86_400.0
        + 25_569.0)
}

/// A compiled workbook behaves as it was compiled: with no `now` it reads the local clock in each run, a clock or an
/// offset of the manifest is read in each run too, and a timestamp or a serial date fixes the moment.
#[cfg(not(target_family = "wasm"))]
#[test]
fn compiled_workbook_reads_the_moment_it_was_compiled_with() -> TestResult {
    if !in_the_zone("compiled_workbook_reads_the_moment_it_was_compiled_with")? {
        return Ok(());
    }
    let hours = |serial: f64, ahead: f64| -> Result<bool, Box<dyn std::error::Error>> {
        Ok((serial - utc_now()? - ahead / 24.0).abs() < 1e-3)
    };
    let run = |declared: Option<&str>| -> Result<f64, Box<dyn std::error::Error>> {
        run_value(
            &compiled_with("NOW()", declared, None)?,
            &RunOptions::default(),
        )
    };
    assert!(hours(run(None)?, 14.0)?, "no moment is the local clock");
    assert!(hours(run(Some(r#""local""#))?, 14.0)?);
    assert!(hours(run(Some(r#""utc""#))?, 0.0)?);
    assert!(hours(run(Some(r#""+05:30""#))?, 5.5)?);
    // A timestamp and a serial date fix the moment, whatever the zone and the offset that is written.
    for declared in [r#""2026-11-27T14:30:00""#, r#""2026-11-27T14:30:00-05:00""#] {
        let payload = compiled_with("NOW()", Some(declared), None)?;
        let first = run_value(&payload, &RunOptions::default())?;
        assert!(
            (first - (46_353.0 + 14.5 / 24.0)).abs() < 1e-9,
            "{declared}"
        );
        assert_eq!(run_value(&payload, &RunOptions::default())?, first);
    }
    assert_eq!(run(Some("46000.5"))?, 46_000.5);
    // The moment that a run gives wins over the one of the manifest.
    let payload = compiled_with("NOW()", Some("46000.5"), None)?;
    for (given, ahead) in [(Now::Utc, 0.0), (Now::Local, 14.0), (offset(-180), -3.0)] {
        let options = RunOptions {
            now: Some(given),
            ..RunOptions::default()
        };
        assert!(hours(run_value(&payload, &options)?, ahead)?, "{given:?}");
    }
    Ok(())
}

/// A timestamp of the manifest is a day of the date system of the workbook that is compiled.
#[test]
fn compiled_workbook_of_the_1904_system_takes_a_timestamp_in_its_system() -> TestResult {
    let mut book = workbook(&[("S", vec![("A1", formula("TODAY()"))])], &[], &[])?;
    book.set_date_system(DateSystem::Date1904);
    let manifest = Manifest::from_json(
        br#"{"version": 2, "outputs": [{"ref": "S!A1"}], "now": "2023-03-15T12:00"}"#,
    )?;
    let payload = compile(&mut book, Some(&manifest), None)?.payload;
    assert_eq!(
        run_value(&payload, &RunOptions::default())?,
        45_000.0 - 1_462.0
    );
    let later = RunOptions {
        now: Some("2023-03-16".parse()?),
        ..RunOptions::default()
    };
    assert_eq!(run_value(&payload, &later)?, 45_001.0 - 1_462.0);
    Ok(())
}

#[test]
fn manifest_rejects_what_it_does_not_define() {
    // A version that is not the current one is refused by the version, before the fields.
    for version in [1, 3] {
        let text = format!(r#"{{"version": {version}}}"#);
        assert!(matches!(
            Manifest::from_json(text.as_bytes()),
            Err(Error::ManifestVersion(found)) if found == version
        ));
    }
    assert!(matches!(
        Manifest::from_json(br#"{"version": 2, "extra": 1}"#),
        Err(Error::Manifest(_))
    ));
    assert!(matches!(
        Manifest::from_json(br#"{"version": 2, "inputs": [{"ref": "A1"}]}"#),
        Err(Error::Reference(_))
    ));
    assert!(matches!(
        Manifest::from_json(
            br#"{"version": 2, "inputs": [{"name": "x", "ref": "S!A1"}, {"name": "x", "ref": "S!A2"}]}"#
        ),
        Err(Error::Duplicate(_))
    ));
}

#[test]
fn a_model_is_decoded_as_it_was_encoded() -> TestResult {
    let original = model()?;
    let (bytes, counts) = encode(&original, None)?;
    assert_eq!(counts.cells, counts.kept);
    let decoded = decode(&bytes)?;
    assert_eq!(decoded.sheets().count(), original.sheets().count());
    for (a, b) in original.sheets().zip(decoded.sheets()) {
        assert_eq!(a.name(), b.name());
        let mut left: Vec<_> = a.cells_by_column().collect();
        let mut right: Vec<_> = b.cells_by_column().collect();
        left.sort_by_key(|(pos, _)| (pos.col, pos.row));
        right.sort_by_key(|(pos, _)| (pos.col, pos.row));
        assert_eq!(left.len(), right.len(), "{}", a.name());
        for ((p, x), (q, y)) in left.iter().zip(&right) {
            assert_eq!(p, q);
            assert_eq!(
                (&x.value, x.formula),
                (&y.value, y.formula),
                "{} {p:?}",
                a.name()
            );
        }
        assert_eq!(a.array_areas(), b.array_areas());
    }
    assert_eq!(decoded.names(), original.names());
    // Encoding what was decoded gives the same bytes.
    assert_eq!(encode(&decoded, None)?.0, bytes);
    Ok(())
}

#[test]
fn a_run_gives_what_the_direct_calculation_gives() -> TestResult {
    let mut original = model()?;
    let compiled = compile(&mut original, None, None)?;
    let mut program = Program::load(&compiled.payload)?;
    let mut inputs = Values::default();
    inputs.0.push((
        "Data!A1:A3".to_owned(),
        Data::Table(vec![
            vec![number(1.0)],
            vec![number(2.0)],
            vec![number(4.0)],
        ]),
    ));
    inputs
        .0
        .push(("Data!B1".to_owned(), Data::Cell(number(2.0))));
    let outputs = program.run(&inputs, &clock())?;

    // The same inputs put in the workbook, and the workbook calculated by the engine.
    let mut direct = model()?;
    for (cell, value) in [("A1", 1.0), ("A2", 2.0), ("A3", 4.0), ("B1", 2.0)] {
        direct.set_result(0, at(cell)?, &Value::Number(value))?;
    }
    recalculate(
        &mut direct,
        Options {
            now: Clock::Fixed(45_000.5),
            all: true,
        },
    )?;
    let calc = direct.sheet("Calc").expect("sheet");
    let want = |cell: &str| -> Scalar {
        Scalar::of(
            &calc
                .get(at(cell).expect("cell"))
                .map_or(ValueRef::Empty, |c| c.value),
        )
    };
    assert_eq!(scalar(&outputs, "Calc!A1"), None, "a range is a table");
    let table = outputs
        .0
        .iter()
        .find(|(k, _)| k == "Calc!A1:A3")
        .map(|(_, d)| d.clone());
    assert_eq!(
        table,
        Some(Data::Table(vec![
            vec![want("A1")],
            vec![want("A2")],
            vec![want("A3")]
        ]))
    );
    assert_eq!(
        scalar(&outputs, "Calc!B1"),
        Some(Scalar::Error("#DIV/0!".to_owned()))
    );
    assert_eq!(scalar(&outputs, "Calc!B3"), Some(number(14.0)));
    assert_eq!(want("A1"), number(7.0));
    assert_eq!(want("A3"), Scalar::Text("low".to_owned()));
    let array = outputs
        .0
        .iter()
        .find(|(k, _)| k == "Calc!D1:D3")
        .map(|(_, d)| d.clone());
    assert_eq!(
        array,
        Some(Data::Table(vec![
            vec![number(2.0)],
            vec![number(4.0)],
            vec![number(8.0)]
        ]))
    );
    Ok(())
}

#[test]
fn declared_outputs_prune_what_no_output_reads() -> TestResult {
    let mut original = model()?;
    let manifest = Manifest::from_json(
        br#"{"version": 2, "inputs": [{"name": "rate", "ref": "Data!B1"},
                                      {"name": "values", "ref": "Data!A1:A3"}],
             "outputs": [{"name": "scaled", "ref": "Calc!A2"}]}"#,
    )?;
    let compiled = compile(&mut original, Some(&manifest), None)?;
    assert!(compiled.report.counts.kept < compiled.report.counts.cells);
    let kept = sheetrs_compile::workbook_of(&compiled.payload)?;
    let has = |sheet: &str, cell: &str| {
        kept.sheet(sheet)
            .and_then(|view| view.get(at(cell).expect("cell")))
            .is_some()
    };
    // The output, what it reads and the declared inputs stay.
    assert!(has("Calc", "A2") && has("Calc", "A1") && has("Data", "A3") && has("Data", "B1"));
    // The presentation, the other formulas and the sheet nothing reads go.
    assert!(!has("Data", "C1") && !has("Data", "D5") && !has("Calc", "B3") && !has("Calc", "D1"));
    assert!(kept.sheet("Notes").is_none());
    assert_eq!(kept.sheets().count(), 2);

    let mut program = Program::load(&compiled.payload)?;
    let mut inputs = Values::default();
    inputs.0.push(("rate".to_owned(), Data::Cell(number(3.0))));
    let outputs = program.run(&inputs, &clock())?;
    assert_eq!(scalar(&outputs, "scaled"), Some(number(181.5)));
    // An input answers to its reference as well as to its name.
    let mut inputs = Values::default();
    inputs
        .0
        .push(("Data!B1".to_owned(), Data::Cell(number(1.0))));
    assert_eq!(
        scalar(&program.run(&inputs, &clock())?, "scaled"),
        Some(number(60.5))
    );
    Ok(())
}

#[test]
fn detected_outputs_prune_what_only_presents() -> TestResult {
    let compiled = compile(&mut model()?, None, None)?;
    assert!(compiled.report.counts.kept < compiled.report.counts.cells);
    let kept = sheetrs_compile::workbook_of(&compiled.payload)?;
    let has = |sheet: &str, cell: &str| {
        kept.sheet(sheet)
            .and_then(|view| view.get(at(cell).expect("cell")))
            .is_some()
    };
    assert!(has("Data", "A1") && has("Data", "B1") && has("Calc", "B2") && has("Calc", "B3"));
    assert!(!has("Data", "C1") && !has("Data", "D5"));
    assert!(kept.sheet("Notes").is_none());
    Ok(())
}

/// Sheets `In`, `Mid` and `Out`: `Out` reads `In`, and nothing reads `Mid`.
fn three(formula_c: &str) -> Result<Workbook, Box<dyn std::error::Error>> {
    workbook(
        &[
            ("In", vec![("A1", num(10.0))]),
            ("Mid", vec![("A1", num(99.0))]),
            ("Out", vec![("A1", formula(formula_c))]),
        ],
        &[],
        &[],
    )
}

#[test]
fn a_middle_sheet_that_no_output_reads_is_dropped() -> TestResult {
    let compiled = compile(&mut three("In!A1*2")?, None, None)?;
    let kept = sheetrs_compile::workbook_of(&compiled.payload)?;
    let names: Vec<_> = kept.sheets().map(|view| view.name().to_owned()).collect();
    assert_eq!(names, ["In", "Out"]);
    let mut program = Program::load(&compiled.payload)?;
    let inputs = Values(vec![("In!A1".to_owned(), Data::Cell(number(4.0)))]);
    assert_eq!(
        scalar(&program.run(&inputs, &clock())?, "Out!A1"),
        Some(number(8.0))
    );
    Ok(())
}

#[test]
fn the_names_of_a_dropped_sheet_are_dropped_with_it() -> TestResult {
    let mut book = three("In!A1*Local")?;
    for (sheet, scope) in [("Out", 2), ("Mid", 1)] {
        book.define_name(sheetrs_core::NamedExpression {
            name: "Local".to_owned(),
            scope: Some(scope),
            expression: if sheet == "Out" {
                "In!$A$1"
            } else {
                "Mid!$A$1"
            }
            .to_owned(),
            hidden: false,
        });
    }
    let compiled = compile(&mut book, None, None)?;
    let kept = sheetrs_compile::workbook_of(&compiled.payload)?;
    // The name of `Out` follows its sheet to the second place; the one of `Mid` goes with it.
    assert_eq!(kept.names().len(), 1);
    assert_eq!(kept.names()[0].scope, Some(1));
    let mut program = Program::load(&compiled.payload)?;
    let inputs = Values(vec![("In!A1".to_owned(), Data::Cell(number(3.0)))]);
    assert_eq!(
        scalar(&program.run(&inputs, &clock())?, "Out!A1"),
        Some(number(9.0))
    );
    Ok(())
}

#[test]
fn a_range_of_sheets_keeps_the_sheets_between_its_ends() -> TestResult {
    let mut book = workbook(
        &[
            ("S1", vec![("A1", num(1.0))]),
            ("S2", vec![("A1", num(2.0))]),
            ("S3", vec![("A1", num(3.0))]),
            ("Res", vec![("A1", formula("SUM(S1:S3!A1)"))]),
        ],
        &[],
        &[],
    )?;
    let manifest = Manifest::from_json(br#"{"version": 2, "outputs": [{"ref": "Res!A1"}]}"#)?;
    let compiled = compile(&mut book, Some(&manifest), None)?;
    let kept = sheetrs_compile::workbook_of(&compiled.payload)?;
    assert_eq!(kept.sheets().count(), 4);
    let mut program = Program::load(&compiled.payload)?;
    assert_eq!(
        scalar(&program.run(&Values::default(), &clock())?, "Res!A1"),
        Some(number(6.0))
    );
    Ok(())
}

#[test]
fn a_call_that_counts_the_sheets_keeps_all_of_them() -> TestResult {
    let mut book = workbook(
        &[
            ("S1", vec![("A1", formula("_xlfn.SHEETS()"))]),
            ("S2", vec![("A1", num(2.0))]),
            ("S3", vec![("A1", num(3.0))]),
        ],
        &[],
        &[],
    )?;
    let compiled = compile(&mut book, None, None)?;
    let kept = sheetrs_compile::workbook_of(&compiled.payload)?;
    assert_eq!(kept.sheets().count(), 3);
    let mut program = Program::load(&compiled.payload)?;
    assert_eq!(
        scalar(&program.run(&Values::default(), &clock())?, "S1!A1"),
        Some(number(3.0))
    );
    // `SHEETS` with a reference counts the sheets of the reference, which stay.
    let mut book = workbook(
        &[
            ("S1", vec![("A1", formula("_xlfn.SHEETS(S2!A1)"))]),
            ("S2", vec![("A1", num(2.0))]),
            ("S3", vec![("A1", num(3.0))]),
        ],
        &[],
        &[],
    )?;
    let compiled = compile(&mut book, None, None)?;
    // `S3` is read by nothing and counted by nothing, so it goes.
    let kept = sheetrs_compile::workbook_of(&compiled.payload)?;
    let names: Vec<_> = kept.sheets().map(|view| view.name().to_owned()).collect();
    assert_eq!(names, ["S1", "S2"]);
    let mut program = Program::load(&compiled.payload)?;
    assert_eq!(
        scalar(&program.run(&Values::default(), &clock())?, "S1!A1"),
        Some(number(1.0))
    );
    Ok(())
}

/// `S!A1` and `S!A2` look at the formula of `S!B1`, in the spelling of XLSX and of ODS; `T` is
/// read by nothing. The output cells read nothing, so the probed cell stays only because it is named.
fn probes(first: &str, second: &str) -> Result<Workbook, Box<dyn std::error::Error>> {
    workbook(
        &[
            (
                "S",
                vec![
                    ("A1", formula(first)),
                    ("A2", formula(second)),
                    ("B1", formula("C1+1")),
                    ("C1", num(5.0)),
                ],
            ),
            ("T", vec![("A1", num(1.0))]),
        ],
        &[],
        &[],
    )
}

#[test]
fn formula_probe_keeps_the_probed_cell() -> TestResult {
    for (first, second) in [
        ("_xlfn.ISFORMULA(B1)", "_xlfn.FORMULATEXT(B1)"),
        ("_xlfn.isformula(B1)", "_xlfn.formulatext( B1 )"),
    ] {
        let manifest = Manifest::from_json(br#"{"version": 2, "outputs": [{"ref": "S!A1:A2"}]}"#)?;
        let compiled = compile(&mut probes(first, second)?, Some(&manifest), None)?;
        let kept = sheetrs_compile::workbook_of(&compiled.payload)?;
        // The probed cell stays with its formula; what that formula reads and the sheet nothing
        // names go.
        let probed = kept
            .sheet("S")
            .and_then(|view| view.get(at("B1").expect("cell")))
            .map(|cell| cell.formula.is_some());
        assert_eq!(probed, Some(true), "{first}");
        assert!(
            kept.sheet("S")
                .and_then(|view| view.get(at("C1").expect("cell")))
                .is_none(),
            "{first}"
        );
        assert!(kept.sheet("T").is_none(), "{first}");
        assert!(compiled.report.warnings.is_empty(), "{first}");
        let mut program = Program::load(&compiled.payload)?;
        let outputs = program.run(&Values::default(), &clock())?;
        let rows = match outputs.0.first() {
            Some((_, Data::Table(rows))) => rows.clone(),
            _ => Vec::new(),
        };
        assert_eq!(
            rows,
            vec![
                vec![Scalar::Bool(true)],
                vec![Scalar::Text("=C1+1".to_owned())]
            ],
            "{first}"
        );
    }
    Ok(())
}

/// A sheet that a formula names only for the place of its cells is not read, and stays: it is
/// after the last sheet that a value is read from.
#[test]
fn sheet_named_only_for_its_place_stays() -> TestResult {
    for (call, want) in [
        ("ROWS(Aux!A1:A10)", 110.0),
        ("COLUMNS(Aux!A1:C1)", 103.0),
        ("ROW(Aux!A4)", 104.0),
        ("COLUMN(Aux!D1)", 104.0),
    ] {
        let mut book = workbook(
            &[
                ("Out", vec![("A1", formula(&format!("{call}+Data!A1")))]),
                ("Data", vec![("A1", num(100.0))]),
                ("Aux", vec![("A1", text("x"))]),
            ],
            &[],
            &[],
        )?;
        let compiled = compile(&mut book, None, None)?;
        let kept = sheetrs_compile::workbook_of(&compiled.payload)?;
        assert_eq!(kept.sheets().count(), 3, "{call}");
        let mut program = Program::load(&compiled.payload)?;
        assert_eq!(
            scalar(&program.run(&Values::default(), &clock())?, "Out!A1"),
            Some(number(want)),
            "{call}"
        );
    }
    Ok(())
}

/// A defined name that looks at formulas cannot be followed to the cells it names, and a name
/// that counts the sheets keeps them all.
#[test]
fn names_that_probe_keep_what_they_cannot_tell() -> TestResult {
    let mut book = workbook(
        &[
            (
                "S",
                vec![
                    ("A1", formula("Probe")),
                    ("B1", formula("C1+1")),
                    ("C1", num(5.0)),
                ],
            ),
            ("T", vec![("A1", num(1.0))]),
        ],
        &[("Probe", "_xlfn.ISFORMULA(S!$B$1)")],
        &[],
    )?;
    let manifest = Manifest::from_json(br#"{"version": 2, "outputs": [{"ref": "S!A1"}]}"#)?;
    let compiled = compile(&mut book, Some(&manifest), None)?;
    assert_eq!(compiled.report.counts.kept, compiled.report.counts.cells);
    assert!(
        compiled
            .report
            .warnings
            .iter()
            .any(|warning| warning.contains("ISFORMULA"))
    );
    let mut program = Program::load(&compiled.payload)?;
    assert_eq!(
        scalar(&program.run(&Values::default(), &clock())?, "S!A1"),
        Some(Scalar::Bool(true))
    );
    // A name that counts the sheets keeps them.
    let mut book = workbook(
        &[
            ("S", vec![("A1", formula("Count"))]),
            ("T", vec![("A1", num(1.0))]),
            ("U", vec![("A1", num(1.0))]),
        ],
        &[("Count", "_xlfn.SHEETS()")],
        &[],
    )?;
    let compiled = compile(&mut book, Some(&manifest), None)?;
    assert_eq!(
        sheetrs_compile::workbook_of(&compiled.payload)?
            .sheets()
            .count(),
        3
    );
    Ok(())
}

/// A call that counts the sheets is found after text that holds the name of the function and a
/// sheet name with a quote, and the sheet after the last one that is read stays.
#[test]
fn counting_call_is_found_by_the_parser() -> TestResult {
    let mut book = workbook(
        &[
            (
                "S1",
                vec![("A1", formula("\"SHEETS()\"&_xlfn.SHEETS(  )&'a''b'!A1"))],
            ),
            ("S2", vec![("A1", num(2.0))]),
            ("a'b", vec![("A1", num(3.0))]),
            ("S4", vec![("A1", num(4.0))]),
        ],
        &[],
        &[],
    )?;
    let compiled = compile(&mut book, None, None)?;
    assert_eq!(
        sheetrs_compile::workbook_of(&compiled.payload)?
            .sheets()
            .count(),
        4
    );
    let mut program = Program::load(&compiled.payload)?;
    assert_eq!(
        scalar(&program.run(&Values::default(), &clock())?, "S1!A1"),
        Some(Scalar::Text("SHEETS()43".to_owned()))
    );
    Ok(())
}

#[test]
fn a_call_that_gives_the_position_of_a_sheet_keeps_its_place() -> TestResult {
    let mut book = three("In!A1+_xlfn.SHEET(Out!A2)")?;
    let compiled = compile(&mut book, None, None)?;
    let kept = sheetrs_compile::workbook_of(&compiled.payload)?;
    // `Mid` stays, emptied of what nothing reads, so that `Out` is still the third sheet.
    assert_eq!(kept.sheets().count(), 3);
    assert!(
        kept.sheet("Mid")
            .and_then(|view| view.get(at("A1").expect("cell")))
            .is_none()
    );
    let mut program = Program::load(&compiled.payload)?;
    assert_eq!(
        scalar(&program.run(&Values::default(), &clock())?, "Out!A1"),
        Some(number(13.0))
    );
    Ok(())
}

#[test]
fn an_array_formula_is_kept_whole() -> TestResult {
    let manifest =
        Manifest::from_json(br#"{"version": 2, "outputs": [{"ref": "Calc!D2"}], "inputs": []}"#)?;
    let compiled = compile(&mut model()?, Some(&manifest), None)?;
    let kept = sheetrs_compile::workbook_of(&compiled.payload)?;
    let view = kept.sheet("Calc").expect("sheet");
    assert_eq!(view.array_areas().len(), 1);
    assert!(view.get(at("D1")?).is_some() && view.get(at("D3")?).is_some());
    assert!(
        kept.sheet("Data")
            .and_then(|v| v.get(at("A3").expect("cell")))
            .is_some()
    );
    let mut program = Program::load(&compiled.payload)?;
    let outputs = program.run(&Values::default(), &clock())?;
    assert_eq!(scalar(&outputs, "Calc!D2"), Some(number(40.0)));
    Ok(())
}

#[test]
fn a_formula_that_calls_indirect_stops_the_pruning() -> TestResult {
    let mut book = workbook(
        &[(
            "S",
            vec![
                ("A1", num(1.0)),
                ("A2", num(2.0)),
                ("B1", formula("INDIRECT(\"A\"&2)")),
                ("C9", text("keep")),
            ],
        )],
        &[],
        &[],
    )?;
    let manifest = Manifest::from_json(br#"{"version": 2, "outputs": [{"ref": "S!B1"}]}"#)?;
    let compiled = compile(&mut book, Some(&manifest), None)?;
    assert_eq!(compiled.report.counts.kept, compiled.report.counts.cells);
    assert!(
        compiled
            .report
            .warnings
            .iter()
            .any(|w| w.contains("INDIRECT"))
    );
    let kept = sheetrs_compile::workbook_of(&compiled.payload)?;
    assert!(
        kept.sheet("S")
            .and_then(|v| v.get(at("C9").expect("cell")))
            .is_some()
    );
    Ok(())
}

#[test]
fn inputs_that_name_no_cell_or_have_the_wrong_shape_are_refused() -> TestResult {
    let compiled = compile(&mut model()?, None, None)?;
    let mut program = Program::load(&compiled.payload)?;
    let give = |name: &str, data: Data| Values(vec![(name.to_owned(), data)]);
    assert!(matches!(
        program.run(&give("Nowhere!A1", Data::Cell(number(1.0))), &clock()),
        Err(Error::NoSuchSheet(_) | Error::UnknownInput(_))
    ));
    assert!(matches!(
        program.run(
            &give("Data!A1:A3", Data::Table(vec![vec![number(1.0)]])),
            &clock()
        ),
        Err(Error::InputValue { .. })
    ));
    // The input is a cell with a formula.
    let manifest = Manifest::from_json(br#"{"version": 2, "inputs": [{"ref": "Calc!A1"}]}"#)?;
    assert!(matches!(
        compile(&mut model()?, Some(&manifest), None),
        Err(Error::InputIsFormula(_))
    ));
    Ok(())
}

#[test]
fn the_payload_of_an_artifact_runs_as_the_one_compiled() -> TestResult {
    let compiled = compile(&mut model()?, None, None)?;
    let bytes = compiled.payload.to_bytes()?;
    let file = artifact(b"\x7fELF-runtime", &bytes);
    let found = payload_of(&file).expect("payload");
    let mut program = sheetrs_compile::load(found)?;
    let outputs = program.run(&Values::default(), &clock())?;
    assert_eq!(scalar(&outputs, "Calc!B3"), Some(number(14.0)));
    Ok(())
}

#[test]
fn volatile_functions_take_the_clock_and_the_seed_that_are_injected() -> TestResult {
    let mut book = workbook(
        &[(
            "S",
            vec![
                ("A1", formula("TODAY()")),
                ("A2", formula("RAND()")),
                ("A3", formula("NOW()-TODAY()")),
            ],
        )],
        &[],
        &[],
    )?;
    let compiled = compile(&mut book, None, None)?;
    let mut program = Program::load(&compiled.payload)?;
    let run = |program: &mut Program, now: f64, seed: u64| -> Result<Values, Error> {
        program.run(
            &Values::default(),
            &RunOptions {
                now: Some(Now::Serial(now)),
                seed: Some(seed),
                all: false,
            },
        )
    };
    let column = |values: &Values| match values.0.first() {
        Some((_, Data::Table(rows))) => rows.iter().map(|row| row[0].clone()).collect::<Vec<_>>(),
        _ => Vec::new(),
    };
    let first = run(&mut program, 45_123.25, 9)?;
    let cells = column(&first);
    assert_eq!(cells[0], number(45_123.0));
    assert_eq!(cells[2], number(0.25));
    assert_eq!(run(&mut program, 45_123.25, 9)?, first);
    assert_ne!(column(&run(&mut program, 45_123.25, 10)?)[1], cells[1]);
    Ok(())
}

#[test]
fn inputs_in_json_set_the_values_of_a_run() -> TestResult {
    let compiled = compile(&mut model()?, None, None)?;
    let mut program = Program::load(&compiled.payload)?;
    let inputs = Values::from_json(br#"{"inputs": {"Data!B1": 2, "Data!A1:A3": [1, 2, 4]}}"#)?;
    let outputs = program.run(&inputs, &clock())?;
    assert_eq!(
        scalar(&outputs, "Calc!B1"),
        Some(Scalar::Error("#DIV/0!".to_owned()))
    );
    let table = outputs
        .0
        .iter()
        .find(|(key, _)| key == "Calc!A1:A3")
        .map(|(_, data)| data.clone());
    assert_eq!(
        table,
        Some(Data::Table(vec![
            vec![number(7.0)],
            vec![number(14.0)],
            vec![Scalar::Text("low".to_owned())],
        ]))
    );
    Ok(())
}

#[test]
fn hidden_rows_are_kept_by_compilation() -> TestResult {
    use sheetrs_core::{LineAttrs, LineVisibility};
    let mut book = Workbook::new();
    let mut builder = book.sheet_builder("S");
    for (row, value) in [(0_u32, 1.0), (1, 2.0), (2, 4.0)] {
        builder.set(CellPos { row, col: 0 }, &num(value))?;
    }
    builder.set(at("B1")?, &formula("SUBTOTAL(109,A1:A3)"))?;
    builder.set_row_run(
        1,
        1,
        &LineAttrs {
            visibility: LineVisibility::Hidden,
            ..LineAttrs::default()
        },
    );
    builder.finish();
    let compiled = compile(&mut book, None, None)?;
    let mut program = Program::load(&compiled.payload)?;
    let outputs = program.run(&Values::default(), &clock())?;
    assert_eq!(scalar(&outputs, "S!B1"), Some(number(5.0)));
    Ok(())
}

fn xlsx_of(book: &Workbook) -> Result<Vec<u8>, Box<dyn std::error::Error>> {
    let mut bytes = std::io::Cursor::new(Vec::new());
    sheetrs_xlsx::write(book, &mut bytes)?;
    Ok(bytes.into_inner())
}

#[test]
fn an_embedded_book_is_written_with_the_inputs_given() -> TestResult {
    use sheetrs_compile::{Book, BookFormat, read_book, write_book};
    // The cached results that the file holds are the ones of the formulas calculated.
    let mut original = model()?;
    recalculate(
        &mut original,
        Options {
            now: Clock::Fixed(45_000.5),
            all: true,
        },
    )?;
    let book = Book {
        format: BookFormat::Xlsx,
        sheet: String::new(),
        bytes: xlsx_of(&original)?,
    };
    let compiled = compile(&mut read_book(&book)?, None, Some(book))?;
    let mut program = Program::load(&compiled.payload)?;
    let inputs = Values::from_json(br#"{"Data!B1": 2, "Data!A1:A3": [1, 2, 4]}"#)?;
    let whole = program.run_book(&inputs, &clock())?;
    let directory = paths::unique_path("embedded_out", "d");
    std::fs::create_dir_all(&directory)?;
    let path = directory.join("embedded_out.xlsx");
    write_book(&whole, BookFormat::Xlsx, &path)?;
    let back = sheetrs_xlsx::read(std::fs::File::open(&path)?)?;
    let calc = back.sheet("Calc").expect("sheet");
    let value = |cell: &str| calc.get(at(cell).expect("cell")).map(|c| c.to_cell().value);
    assert_eq!(value("A1"), Some(Value::Number(7.0)));
    assert_eq!(value("A2"), Some(Value::Number(14.0)));
    assert_eq!(value("B3"), Some(Value::Number(14.0)));
    // The same inputs through the compiled form give the same outputs.
    let mut running = Program::load(&compiled.payload)?;
    let outputs = running.run(&inputs, &clock())?;
    assert_eq!(scalar(&outputs, "Calc!B3"), Some(number(14.0)));
    // Delimited text holds one sheet: each sheet gets a file, named as the office names them.
    let csv = directory.join("embedded_out.csv");
    write_book(&whole, BookFormat::Csv, &csv)?;
    assert!(std::fs::read_to_string(directory.join("embedded_out-Calc.csv"))?.contains("7,"));
    for view in whole.sheets() {
        assert!(
            directory
                .join(format!("embedded_out-{}.csv", view.name()))
                .exists()
        );
    }
    std::fs::remove_dir_all(&directory)?;
    Ok(())
}

#[test]
fn a_payload_without_an_embedded_book_refuses_to_write_one() -> TestResult {
    let compiled = compile(&mut model()?, None, None)?;
    let mut program = Program::load(&compiled.payload)?;
    assert!(matches!(
        program.run_book(&Values::default(), &clock()),
        Err(Error::NotEmbedded)
    ));
    Ok(())
}

#[test]
fn a_cell_or_a_stretch_of_an_input_range_is_an_input() -> TestResult {
    let compiled = compile(&mut model()?, None, None)?;
    let mut program = Program::load(&compiled.payload)?;
    let give = |name: &str, data: Data| Values(vec![(name.to_owned(), data)]);
    // One cell and a stretch of the rectangle `Data!A1:A3` that the detection found.
    let outputs = program.run(&give("Data!A2", Data::Cell(number(100.0))), &clock())?;
    let table = outputs
        .0
        .iter()
        .find(|(k, _)| k == "Calc!A1:A3")
        .map(|(_, d)| d.clone());
    assert_eq!(
        table.as_ref().map(|data| match data {
            Data::Table(rows) => rows[0][0].clone(),
            Data::Cell(scalar) => scalar.clone(),
        }),
        Some(number(140.5))
    );
    assert!(matches!(
        program.run(
            &give("Data!A2:A9", Data::Table(vec![vec![number(1.0)]; 8])),
            &clock()
        ),
        Err(Error::UnknownInput(_))
    ));
    // The values the inputs have now are the input data of a run that changes nothing.
    let template = program.inputs();
    let before = program.run(&Values::default(), &clock())?;
    assert_eq!(program.run(&template, &clock())?, before);
    Ok(())
}

fn volatile_model() -> Result<Workbook, Box<dyn std::error::Error>> {
    workbook(
        &[
            (
                "In",
                vec![("A1", num(1.0)), ("A2", num(2.0)), ("A3", num(3.0))],
            ),
            (
                "Out",
                vec![
                    ("A1", formula("In!A1*10")),
                    ("A2", formula("A1+1")),
                    ("A3", formula("In!A2*10")),
                    ("A4", formula("RAND()")),
                    ("A5", formula("A4*In!A3")),
                    ("A6", formula("In!A3+0")),
                    ("A7", formula("SUM(A1:A3)")),
                ],
            ),
        ],
        &[],
        &[],
    )
}

fn calculated(program: &mut Program, inputs: &Values) -> Result<usize, Box<dyn std::error::Error>> {
    program.run(inputs, &clock())?;
    Ok(program.report().map_or(0, |report| report.calculated))
}

#[test]
fn only_the_dependents_of_the_changed_inputs_are_calculated() -> TestResult {
    let compiled = compile(&mut volatile_model()?, None, None)?;
    let mut program = Program::load(&compiled.payload)?;
    let give = |cell: &str, value: f64| Values(vec![(cell.to_owned(), Data::Cell(number(value)))]);
    // Nothing changes: the volatile formula and what reads it are the only ones that are pending.
    assert_eq!(calculated(&mut program, &Values::default())?, 2);
    // The value an input has is not a change.
    assert_eq!(calculated(&mut program, &give("In!A1", 1.0))?, 2);
    // A1 feeds Out!A1, which feeds A2 and A7; plus the volatile pair.
    assert_eq!(calculated(&mut program, &give("In!A1", 5.0))?, 5);
    // A2 feeds Out!A3 and A7.
    assert_eq!(calculated(&mut program, &give("In!A2", 9.0))?, 4);
    // A3 feeds Out!A5, which is volatile already, and A6.
    assert_eq!(calculated(&mut program, &give("In!A3", 4.0))?, 3);
    // Two inputs together calculate the union of what they feed.
    let both = Values(vec![
        ("In!A1".to_owned(), Data::Cell(number(6.0))),
        ("In!A3".to_owned(), Data::Cell(number(7.0))),
    ]);
    assert_eq!(calculated(&mut program, &both)?, 6);
    Ok(())
}

#[test]
fn a_compiled_run_gives_what_the_runtime_flow_gives() -> TestResult {
    use sheetrs_compile::{Book, BookFormat, read_book, reference_run};
    let mut original = volatile_model()?;
    recalculate(
        &mut original,
        Options {
            now: Clock::Fixed(45_000.5),
            all: true,
        },
    )?;
    let book = Book {
        format: BookFormat::Xlsx,
        sheet: String::new(),
        bytes: xlsx_of(&original)?,
    };
    let compiled = compile(&mut read_book(&book)?, None, Some(book.clone()))?;
    let bytes = compiled.payload.to_bytes()?;
    let mut program = Program::load_bytes(&bytes, false)?;
    let scenarios = [
        r"{}",
        r#"{"In!A1": 5}"#,
        r#"{"In!A1": -2.5, "In!A2": 0, "In!A3": 1e300}"#,
    ];
    for scenario in scenarios {
        let inputs = Values::from_json(scenario.as_bytes())?;
        let (reference, _) = reference_run(
            &compiled.payload.manifest,
            read_book(&book)?,
            &inputs,
            &clock(),
        )?;
        let compiled_outputs = program.run(&inputs, &clock())?;
        assert_eq!(
            serde_json::to_string(&compiled_outputs)?,
            serde_json::to_string(&reference)?,
            "{scenario}"
        );
    }
    Ok(())
}

#[test]
fn a_compiled_run_that_calculates_everything_gives_what_the_runtime_flow_gives() -> TestResult {
    use sheetrs_compile::{Book, BookFormat, read_book, reference_run};
    let mut original = volatile_model()?;
    recalculate(
        &mut original,
        Options {
            now: Clock::Fixed(45_000.5),
            all: true,
        },
    )?;
    let book = Book {
        format: BookFormat::Xlsx,
        sheet: String::new(),
        bytes: xlsx_of(&original)?,
    };
    let compiled = compile(&mut read_book(&book)?, None, Some(book.clone()))?;
    let bytes = compiled.payload.to_bytes()?;
    let mut program = Program::load_bytes(&bytes, false)?;
    for scenario in [
        r"{}",
        r#"{"In!A1": 5}"#,
        r#"{"In!A1": -2.5, "In!A2": 0, "In!A3": 1e300}"#,
    ] {
        let inputs = Values::from_json(scenario.as_bytes())?;
        let (reference, _) = reference_run(
            &compiled.payload.manifest,
            read_book(&book)?,
            &inputs,
            &clock_all(),
        )?;
        let compiled_outputs = program.run(&inputs, &clock_all())?;
        assert_eq!(
            serde_json::to_string(&compiled_outputs)?,
            serde_json::to_string(&reference)?,
            "{scenario}"
        );
        let report = program.report().ok_or("no report")?;
        assert_eq!(report.calculated, report.formulas, "{scenario}");
    }
    // Without `all` the same program calculates only what the inputs change and what is volatile.
    program.run(&Values::from_json(br#"{"In!A1": 6}"#)?, &clock())?;
    let pending = program.report().ok_or("no report")?;
    assert!(pending.calculated < pending.formulas);
    Ok(())
}

#[test]
fn a_compiled_run_with_iteration_gives_what_the_runtime_flow_gives() -> TestResult {
    use sheetrs_compile::{Book, BookFormat, read_book, reference_run};
    use sheetrs_core::{Iteration, Settings};
    let mut original = workbook(
        &[(
            "S",
            vec![
                ("A1", num(10.0)),
                ("B1", formula("C1*0.5+A1")),
                ("C1", formula("B1*0.25")),
                ("D1", formula("B1+1")),
            ],
        )],
        &[],
        &[],
    )?;
    original.set_settings(Settings {
        iteration: Iteration {
            enabled: true,
            steps: 100,
            minimum_change: 0.001,
        },
        ..Settings::default()
    });
    recalculate(
        &mut original,
        Options {
            now: Clock::Fixed(45_000.5),
            all: true,
        },
    )?;
    let book = Book {
        format: BookFormat::Xlsx,
        sheet: String::new(),
        bytes: xlsx_of(&original)?,
    };
    let compiled = compile(&mut read_book(&book)?, None, Some(book.clone()))?;
    let mut program = Program::load(&compiled.payload)?;
    // The loop is pending in every run, and a second run starts from what the first left.
    for scenario in [r"{}", r#"{"S!A1": 20}"#, r#"{"S!A1": 20}"#] {
        let inputs = Values::from_json(scenario.as_bytes())?;
        let (reference, _) = reference_run(
            &compiled.payload.manifest,
            read_book(&book)?,
            &inputs,
            &clock(),
        )?;
        let run = program.run(&inputs, &clock())?;
        assert_eq!(
            serde_json::to_string(&run)?,
            serde_json::to_string(&reference)?,
            "{scenario}"
        );
    }
    Ok(())
}

fn with_macros(mut book: Workbook) -> Workbook {
    book.add_macro_module(sheetrs_core::MacroModule {
        kind: sheetrs_core::MacroKind::Vba,
        library: "VBAProject".to_owned(),
        name: "Module1".to_owned(),
    });
    book
}

#[test]
fn macro_warning_follows_the_formulas_that_stay() -> TestResult {
    // A call to a macro in a cell that the outputs read: the warning is given when it is
    // compiled and when the artifact is loaded, and the modules travel with the form.
    let manifest = Manifest::from_json(
        br#"{"version": 2,"inputs":[{"ref":"In!A1"}],"outputs":[{"ref":"Out!A1"}]}"#,
    )?;
    let used = compile(
        &mut with_macros(three("MYMACRO(In!A1)")?),
        Some(&manifest),
        None,
    )?;
    assert_eq!(
        used.report.security_warning,
        Some(sheetrs_core::MACRO_WARNING)
    );
    assert_eq!(
        sheetrs_compile::workbook_of(&used.payload)?
            .macro_modules()
            .len(),
        1
    );
    let program = sheetrs_compile::load(&used.payload.to_bytes()?)?;
    assert_eq!(
        program.security_warning(),
        Some(sheetrs_core::MACRO_WARNING)
    );

    // The macro is called by a cell that the pruning removes: no cell that stays uses it.
    let mut book = with_macros(workbook(
        &[
            ("In", vec![("A1", num(10.0))]),
            ("Mid", vec![("A1", formula("MYMACRO(1)"))]),
            ("Out", vec![("A1", formula("In!A1*2"))]),
        ],
        &[],
        &[],
    )?);
    let pruned = compile(&mut book, Some(&manifest), None)?;
    assert_eq!(pruned.report.security_warning, None);
    let program = sheetrs_compile::load(&pruned.payload.to_bytes()?)?;
    assert_eq!(program.security_warning(), None);
    assert_eq!(program.manifest().outputs.len(), 1);

    // Without macro code a call to a name that does not exist is not a macro.
    let plain = compile(&mut three("MYMACRO(In!A1)")?, Some(&manifest), None)?;
    assert_eq!(plain.report.security_warning, None);
    Ok(())
}

/// The data validations of the book reach the written book through the embedded template.
#[test]
fn embedded_book_keeps_data_validations() -> TestResult {
    use sheetrs_compile::{Book, BookFormat, read_book};
    use sheetrs_core::{Validation, ValidationKind};
    let mut original = Workbook::new();
    let mut builder = original.sheet_builder("S");
    builder.set(at("A1")?, &num(1.0))?;
    builder.set(at("B1")?, &formula("A1*2"))?;
    let mut list = Validation::new(vec![(at("C1")?, at("C3")?)], ValidationKind::List);
    list.items = vec!["yes".to_owned(), "no".to_owned()];
    list.allow_blank = true;
    builder.add_validation(list.clone());
    builder.finish();
    recalculate(
        &mut original,
        Options {
            now: Clock::Fixed(45_000.5),
            all: true,
        },
    )?;
    let book = Book {
        format: BookFormat::Xlsx,
        sheet: String::new(),
        bytes: xlsx_of(&original)?,
    };
    let compiled = compile(&mut read_book(&book)?, None, Some(book))?;
    let mut program = Program::load(&compiled.payload)?;
    let inputs = Values::from_json(br#"{"S!A1": 4}"#)?;
    let whole = program.run_book(&inputs, &clock())?;
    let view = whole.sheet("S").expect("sheet");
    assert_eq!(view.validations(), [list]);
    Ok(())
}

/// The number formats of the workbook that a compiled workbook carries come out of the embedded
/// file, with the values of the inputs put in, while the compiled form holds values only.
#[test]
fn embedded_book_keeps_number_formats() -> TestResult {
    use sheetrs_compile::{Book, BookFormat, read_book};
    let mut original = Workbook::new();
    let percent = original.style_for_format("0.00%");
    let mut builder = original.sheet_builder("S");
    builder.set(at("A1")?, &num(0.25))?;
    builder.set_cell_style(at("A1")?, percent);
    builder.set(at("B1")?, &formula("A1*2"))?;
    builder.finish();
    recalculate(
        &mut original,
        Options {
            now: Clock::Fixed(45_000.5),
            all: true,
        },
    )?;
    let book = Book {
        format: BookFormat::Xlsx,
        sheet: String::new(),
        bytes: xlsx_of(&original)?,
    };
    let compiled = compile(&mut read_book(&book)?, None, Some(book))?;
    let mut program = Program::load(&compiled.payload)?;
    let inputs = Values::from_json(br#"{"S!A1": 0.5}"#)?;
    let whole = program.run_book(&inputs, &clock())?;
    assert_eq!(whole.number_format_of(0, at("A1")?), "0.00%");
    let view = whole.sheet("S").expect("sheet");
    assert_eq!(
        view.get(at("B1")?).map(|cell| cell.to_cell().value),
        Some(Value::Number(1.0))
    );
    Ok(())
}

/// A formula that the parser does not read calls nothing: it is an error value like any other, and
/// the compilation prunes as usual. The compiler warns that cells holding an error value stay.
#[test]
fn unreadable_formula_is_an_error_value_that_is_warned() -> TestResult {
    let mut original = workbook(
        &[
            (
                "S",
                vec![
                    ("A1", num(1.0)),
                    ("B1", formula("A1:")),
                    ("C1", formula("SHEETS()+(")),
                    ("D5", num(99.0)),
                ],
            ),
            ("T", vec![("A1", num(5.0))]),
        ],
        &[],
        &[],
    )?;
    let manifest = Manifest::from_json(
        br#"{"version": 2, "inputs": [{"ref": "S!A1"}], "outputs": [{"ref": "S!B1:C1"}]}"#,
    )?;
    let compiled = compile(&mut original, Some(&manifest), None)?;
    let warnings = &compiled.report.warnings;
    assert!(
        warnings
            .iter()
            .any(|warning| warning.starts_with("2 cells that stay hold an error value")),
        "{warnings:?}"
    );
    assert!(
        !warnings
            .iter()
            .any(|warning| warning.contains("every cell is kept")),
        "{warnings:?}"
    );
    let kept = sheetrs_compile::workbook_of(&compiled.payload)?;
    assert!(kept.sheet("T").is_none());
    assert!(
        kept.sheet("S")
            .and_then(|view| view.get(at("D5").expect("cell")))
            .is_none()
    );
    let mut program = Program::load(&compiled.payload)?;
    let outputs = program.run(&Values::default(), &clock())?;
    let rows = match outputs.0.first() {
        Some((_, Data::Table(rows))) => rows.clone(),
        _ => Vec::new(),
    };
    assert_eq!(
        rows,
        vec![vec![
            Scalar::Error("Err:520".to_owned()),
            Scalar::Error("Err:511".to_owned())
        ]]
    );
    Ok(())
}

/// No warning when the cells that stay hold no error value.
#[test]
fn no_error_values_no_warning() -> TestResult {
    let mut original = workbook(
        &[("S", vec![("A1", num(1.0)), ("B1", formula("A1*2"))])],
        &[],
        &[],
    )?;
    let compiled = compile(&mut original, None, None)?;
    assert_eq!(compiled.report.warnings, Vec::<String>::new());
    Ok(())
}

/// A workbook that calculates with precision as shown: `A1` and `A2` are numbers in `0.00`, `B1` a
/// formula that reads them, and `C1` an array formula that reads them in a cell that has `0`.
fn shown_book() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut book = Workbook::new();
    book.set_settings(sheetrs_core::Settings {
        precision_as_shown: true,
        ..sheetrs_core::Settings::default()
    });
    let two_places = book.style_for_format("0.00");
    let whole = book.style_for_format("0");
    let mut sheet = book.sheet_builder("S");
    for (address, cell, style) in [
        ("A1", num(1.005), Some(two_places)),
        ("A2", num(2.675), Some(two_places)),
        ("B1", formula("A1*100+A2*100"), Some(whole)),
        ("B2", formula("SUM(A1:A2)"), None),
    ] {
        sheet.set(at(address)?, &cell)?;
        if let Some(style) = style {
            sheet.set_cell_style(at(address)?, style);
        }
    }
    sheet.fill_array(at("C1")?, at("C2")?, "A1:A2*100")?;
    sheet.set_cell_style(at("C1")?, whole);
    sheet.finish();
    Ok(book)
}

#[test]
fn compiled_form_calculates_with_precision_as_shown_as_the_workbook_does() -> TestResult {
    let manifest = Manifest::from_json(
        br#"{"version": 2, "inputs": [{"ref": "S!A1:A2"}],
             "outputs": [{"ref": "S!B1:B2"}, {"ref": "S!C1:C2"}]}"#,
    )?;
    let mut book = shown_book()?;
    let compiled = compile(&mut book, Some(&manifest), None)?;
    let decoded = decode(&compiled.payload.model)?;
    for pos in ["A1", "A2", "B1", "C1"] {
        assert_eq!(
            decoded.number_format_of(0, at(pos)?),
            shown_book()?.number_format_of(0, at(pos)?),
            "{pos}"
        );
    }
    let inputs = Values(vec![(
        "S!A1:A2".into(),
        Data::Table(vec![
            vec![Scalar::Number(0.125)],
            vec![Scalar::Number(7.555)],
        ]),
    )]);
    let (reference, _) = sheetrs_compile::reference_run(
        manifest.to_json()?.as_bytes(),
        shown_book()?,
        &inputs,
        &clock(),
    )?;
    let mut program = Program::load(&compiled.payload)?;
    assert_eq!(program.run(&inputs, &clock())?, reference);
    assert_eq!(program.run(&Values::default(), &clock_all())?, reference);
    // The inputs are 0.125 and 7.555, which `A1` and `A2` show as 0.13 and 7.56 (precision as shown):
    // `B1` is 13 + 756 and the array cell `C1` is 13.
    let first = table(&reference, "S!B1:B2").ok_or("the outputs of B")?;
    assert_eq!(first[0], vec![Scalar::Number(769.0)]);
    let second = table(&reference, "S!C1:C2").ok_or("the outputs of C")?;
    assert_eq!(second[0], vec![Scalar::Number(13.0)]);
    Ok(())
}

#[test]
fn pruning_keeps_the_label_that_a_name_stands_for() -> TestResult {
    let mut book = Workbook::new();
    book.set_formula_grammar(sheetrs_core::FormulaGrammar::OpenFormula);
    book.set_settings(sheetrs_core::Settings::ods_absent());
    let mut sheet = book.sheet_builder("S");
    for (address, cell) in [
        ("A1", text("Sales")),
        ("A2", num(10.0)),
        ("A3", num(20.0)),
        // The label of a farther cell, which the nearest one wins over.
        ("H1", text("Sales")),
        ("D2", formula("of:=Sales*2")),
    ] {
        sheet.set(at(address)?, &cell)?;
    }
    sheet.finish();
    let manifest = Manifest::from_json(
        br#"{"version": 2, "inputs": [{"ref": "S!A2"}], "outputs": [{"ref": "S!D2"}]}"#,
    )?;
    let compiled = compile(&mut book, Some(&manifest), None)?;
    let kept = decode(&compiled.payload.model)?;
    for address in ["A1", "A2", "A3", "H1"] {
        let pos = at(address)?;
        let held = kept.sheet("S").and_then(|view| view.get(pos));
        assert!(held.is_some(), "{address}");
    }
    let mut program = Program::load(&compiled.payload)?;
    let inputs = Values(vec![("S!A2".into(), Data::Cell(Scalar::Number(7.0)))]);
    let outputs = program.run(&inputs, &clock())?;
    assert_eq!(scalar(&outputs, "S!D2"), Some(Scalar::Number(14.0)));
    Ok(())
}

/// A workbook with a dynamic array that reads the three inputs and spills over three cells.
fn spill_book() -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut book = Workbook::new();
    let mut sheet = book.sheet_builder("S");
    for (address, cell) in [("B1", num(1.0)), ("B2", num(2.0)), ("B3", num(3.0))] {
        sheet.set(at(address)?, &cell)?;
    }
    sheet.fill_array(at("D1")?, at("D1")?, "B1:B3*2")?;
    sheet.mark_dynamic_array(at("D1")?);
    sheet.finish();
    let spill = Value::Error(sheetrs_core::ErrorKind::Other("#SPILL!".into()));
    book.set_result(0, at("D1")?, &spill)?;
    Ok(book)
}

#[test]
fn compiled_run_calculates_a_dynamic_array_whole_as_the_workbook_with_the_inputs_does() -> TestResult
{
    let manifest = Manifest::from_json(
        br#"{"version": 2, "inputs": [{"ref": "S!B1:B3"}], "outputs": [{"ref": "S!D1:D3"}]}"#,
    )?;
    let mut book = spill_book()?;
    let compiled = compile(&mut book, Some(&manifest), None)?;
    let inputs = Values(vec![(
        "S!B1:B3".into(),
        Data::Table(vec![
            vec![Scalar::Number(1.0)],
            vec![Scalar::Number(10.0)],
            vec![Scalar::Number(7.0)],
        ]),
    )]);
    let (reference, _) = sheetrs_compile::reference_run(
        manifest.to_json()?.as_bytes(),
        spill_book()?,
        &inputs,
        &clock(),
    )?;
    let mut program = Program::load(&compiled.payload)?;
    assert_eq!(program.run(&inputs, &clock())?, reference);
    let Some(Data::Table(rows)) = reference.0.first().map(|(_, data)| data.clone()) else {
        return Err("the outputs are a table".into());
    };
    assert_eq!(rows[1], vec![Scalar::Number(20.0)]);
    Ok(())
}

#[test]
fn compiled_run_spills_a_dynamic_array_of_another_size_as_the_workbook_with_the_inputs_does()
-> TestResult {
    let sized = |size: f64| -> Result<Workbook, Box<dyn std::error::Error>> {
        let mut book = Workbook::new();
        let mut sheet = book.sheet_builder("S");
        sheet.set(at("D1")?, &num(size))?;
        sheet.fill_array(at("A1")?, at("A1")?, "_xlfn.SEQUENCE(D1)")?;
        sheet.mark_dynamic_array(at("A1")?);
        sheet.finish();
        let spill = Value::Error(sheetrs_core::ErrorKind::Other("#SPILL!".into()));
        book.set_result(0, at("A1")?, &spill)?;
        Ok(book)
    };
    let manifest = Manifest::from_json(
        br#"{"version": 2, "inputs": [{"ref": "S!D1"}], "outputs": [{"ref": "S!A1:A5"}]}"#,
    )?;
    let compiled = compile(&mut sized(3.0)?, Some(&manifest), None)?;
    for size in [5.0, 2.0] {
        let inputs = Values(vec![("S!D1".into(), Data::Cell(Scalar::Number(size)))]);
        let (reference, _) = sheetrs_compile::reference_run(
            manifest.to_json()?.as_bytes(),
            sized(3.0)?,
            &inputs,
            &clock(),
        )?;
        let mut program = Program::load(&compiled.payload)?;
        let outputs = program.run(&inputs, &clock())?;
        assert_eq!(outputs, reference, "{size}");
        // The array spills over as many cells as the input says, and the rest of the output is empty.
        let rows = table(&outputs, "S!A1:A5").ok_or("the outputs are a table")?;
        let expected: Vec<Vec<Scalar>> = (1..=5)
            .map(|row| {
                vec![if f64::from(row) <= size {
                    Scalar::Number(f64::from(row))
                } else {
                    Scalar::Empty
                }]
            })
            .collect();
        assert_eq!(rows, expected, "{size}");
    }
    Ok(())
}

#[test]
fn compiled_run_reads_the_line_breaks_of_the_text_as_the_workbook_it_was_compiled_from()
-> TestResult {
    let manifest = Manifest::from_json(
        br#"{"version": 2, "inputs": [{"ref": "S!A1"}], "outputs": [{"ref": "S!B1"}]}"#,
    )?;
    let length = |breaks| -> Result<Option<Scalar>, Box<dyn std::error::Error>> {
        let mut book = workbook(
            &[("S", vec![("A1", text("a")), ("B1", formula("LEN(A1)"))])],
            &[],
            &[],
        )?;
        let settings = Settings {
            cell_line_breaks: breaks,
            ..book.settings().clone()
        };
        book.set_settings(settings);
        let compiled = compile(&mut book, Some(&manifest), None)?;
        let mut program = Program::load(&compiled.payload)?;
        let inputs = Values(vec![(
            "S!A1".into(),
            Data::Cell(Scalar::Text("x\ny".into())),
        )]);
        Ok(scalar(&program.run(&inputs, &clock())?, "S!B1"))
    };
    assert_eq!(
        length(sheetrs_core::CellLineBreaks::Kept)?,
        Some(Scalar::Number(3.0))
    );
    assert_eq!(
        length(sheetrs_core::CellLineBreaks::Dropped)?,
        Some(Scalar::Number(2.0))
    );
    Ok(())
}

/// The warnings of the calculation of the compilation are those of the compilation: a platform with no time zone reads
/// the local clock as UTC and says so, when a formula calls `NOW`.
#[test]
fn compilation_carries_the_warnings_of_its_calculation() -> TestResult {
    let compile_with =
        |formula_text: &str, now: Now| -> Result<Vec<String>, Box<dyn std::error::Error>> {
            let mut book = workbook(&[("S", vec![("A1", formula(formula_text))])], &[], &[])?;
            let manifest = Manifest::from_json(br#"{"version": 2, "outputs": [{"ref": "S!A1"}]}"#)?;
            Ok(compile_at(&mut book, Some(&manifest), None, Some(now))?
                .report
                .warnings)
        };
    let local = compile_with("NOW()", Now::Local)?;
    let has_zone = !cfg!(target_family = "wasm");
    assert_eq!(
        local.iter().any(|warning| warning.contains("local")),
        !has_zone,
        "{local:?}"
    );
    assert_eq!(compile_with("1+1", Now::Local)?.len(), 0);
    assert_eq!(compile_with("NOW()", Now::Utc)?.len(), 0);
    Ok(())
}
