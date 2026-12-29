//! The compiler: manifest, detection, pruning, the compiled form and the run.

mod common;
mod paths;

use common::{TestResult, at, formula, num, text, workbook};
use sheetrs_calc::{Clock, Options, recalculate};
use sheetrs_compile::{
    Data, Entries, Error, Manifest, Now, Offset, Program, RunOptions, Scalar, Values, artifact,
    compile, compile_at, decode, detect, detect_outputs, encode, payload_of,
};
use sheetrs_core::{CellPos, DateSystem, Settings, Value, Workbook};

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

/// The references of the outputs and of the inputs that the detection finds in the workbook of [`model`].
fn detected_references() -> Result<(Vec<String>, Vec<String>), Box<dyn std::error::Error>> {
    let manifest = detect(&model()?)?;
    let targets =
        |entries: sheetrs_compile::Entries| -> Result<Vec<String>, sheetrs_compile::Error> {
            Ok(entries
                .places()?
                .into_iter()
                .map(|(_, target)| target.to_string())
                .collect())
        };
    Ok((targets(manifest.outputs)?, targets(manifest.inputs)?))
}

fn names_of(entries: &sheetrs_compile::Entries) -> Vec<&str> {
    match &entries.names {
        sheetrs_compile::Names::Defined(pairs) => {
            pairs.0.iter().map(|(name, _)| name.as_str()).collect()
        }
        sheetrs_compile::Names::Declared(names) => names.iter().map(String::as_str).collect(),
    }
}

#[test]
fn detection_lists_every_named_range_of_each_side_and_every_continuous_range() -> TestResult {
    let book = workbook(
        &[(
            "S",
            vec![
                ("A1", num(1.0)),
                ("A2", num(2.0)),
                ("A3", num(3.0)),
                ("B1", formula("A1+A2+A3")),
            ],
        )],
        &[
            ("First", "S!$A$1"),
            ("Whole", "S!$A$1:$A$3"),
            ("Result", "S!$B$1"),
            ("Both", "S!$A$1:$B$1"),
            ("Far", "S!$D$9"),
        ],
        &[],
    )?;
    let manifest = detect(&book)?;
    assert_eq!(names_of(&manifest.inputs), ["First", "Whole"]);
    assert_eq!(manifest.inputs.refs, ["S!A1:A3"]);
    assert_eq!(names_of(&manifest.outputs), ["Result", "Both"]);
    assert_eq!(manifest.outputs.refs, ["S!B1"]);
    Ok(())
}

#[test]
fn a_detected_manifest_with_names_and_references_of_the_same_range_compiles() -> TestResult {
    let mut book = model()?;
    let manifest = detect(&book)?;
    compile(&mut book, Some(&manifest), None)?;
    Ok(())
}

#[test]
fn detection_takes_formulas_as_outputs() -> TestResult {
    let (outputs, _) = detected_references()?;
    for reference in ["Calc!A1:A3", "Calc!B1", "Calc!B3", "Calc!D1:D3"] {
        assert!(
            outputs.iter().any(|o| o == reference),
            "{reference} {outputs:?}"
        );
    }
    Ok(())
}

#[test]
fn detection_takes_the_constants_that_formulas_read_as_inputs() -> TestResult {
    let (_, inputs) = detected_references()?;
    for reference in ["Data!A1:A3", "Data!B1", "Calc!B2"] {
        assert!(
            inputs.iter().any(|i| i == reference),
            "{reference} {inputs:?}"
        );
    }
    Ok(())
}

#[test]
fn detection_leaves_out_the_labels_and_the_cells_nothing_reads() -> TestResult {
    let (_, inputs) = detected_references()?;
    assert!(
        !inputs
            .iter()
            .any(|i| i.contains("C1") || i.contains("D5") || i.starts_with("Notes")),
        "{inputs:?}"
    );
    Ok(())
}

/// A workbook whose sheets share what they depend on: a sheet reads constants through another, a
/// sheet of constants has no formula, and a later sheet reads what `INDIRECT` points to.
fn sheets_that_share_precedents(
    last: &str,
) -> Result<sheetrs_core::Workbook, Box<dyn std::error::Error>> {
    workbook(
        &[
            ("Constants", vec![("A1", num(1.0)), ("B1", num(2.0))]),
            ("First", vec![("A1", formula("Constants!A1"))]),
            ("Second", vec![("A1", formula("First!A1+1"))]),
            ("Last", vec![("A1", formula(last))]),
        ],
        &[("Total", "Second!$A$1")],
        &[],
    )
}

#[test]
fn detection_reads_the_formulas_of_every_sheet() -> TestResult {
    let book = sheets_that_share_precedents("Second!A1*2")?;
    assert_eq!(detect(&book)?.inputs.refs, ["Constants!A1"]);
    // Any constant may be read by `INDIRECT`.
    let book = sheets_that_share_precedents("SUM(INDIRECT(\"Second!A1\"))")?;
    assert_eq!(detect(&book)?.inputs.refs, ["Constants!A1:B1"]);
    Ok(())
}

#[test]
fn the_outputs_detected_alone_are_those_of_the_detection() -> TestResult {
    for book in [model()?, sheets_that_share_precedents("Second!A1*2")?] {
        let alone = detect_outputs(&book);
        assert_eq!(alone.inputs.refs, Vec::<String>::new());
        assert_eq!(alone.outputs, detect(&book)?.outputs);
    }
    Ok(())
}

/// The references of the inputs that the detection finds in a sheet `S` with the cells `cells`.
fn inputs_of(
    cells: Vec<(&str, sheetrs_core::Cell)>,
) -> Result<Vec<String>, Box<dyn std::error::Error>> {
    let book = workbook(&[("S", cells)], &[], &[])?;
    Ok(detect(&book)?.inputs.refs)
}

/// A blank cell that a formula names by itself is an input; a blank cell inside a range is not.
#[test]
fn detection_takes_a_blank_cell_named_alone_as_input() -> TestResult {
    let inputs = inputs_of(vec![
        ("A1", formula("B1+SUM(C1:C3)")),
        ("C1", num(1.0)),
        ("C3", num(3.0)),
        ("E1", text("label")),
    ])?;
    assert_eq!(inputs, ["S!B1:C1", "S!C3"]);
    Ok(())
}

/// When a formula reads cells that its text does not name, every constant is an input.
#[test]
fn detection_takes_every_constant_as_input_when_the_reads_are_unknown() -> TestResult {
    let inputs = inputs_of(vec![
        ("A1", formula("INDIRECT(\"C\"&2)")),
        ("C2", num(2.0)),
        ("E1", text("label")),
    ])?;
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
fn now_reads_a_clock() -> TestResult {
    assert_eq!("local".parse::<Now>()?, Now::Local);
    assert_eq!("utc".parse::<Now>()?, Now::Utc);
    Ok(())
}

#[test]
fn now_reads_an_offset() -> TestResult {
    assert_eq!("+05:30".parse::<Now>()?, offset(330));
    assert_eq!("-03:00".parse::<Now>()?, offset(-180));
    assert_eq!("+00:00".parse::<Now>()?, offset(0));
    assert_eq!("-00:00".parse::<Now>()?, offset(0));
    assert_eq!("+23:59".parse::<Now>()?, offset(1_439));
    Ok(())
}

#[test]
fn now_reads_a_serial() -> TestResult {
    assert_eq!("46000.5".parse::<Now>()?, Now::Serial(46_000.5));
    Ok(())
}

#[test]
fn a_serial_fixes_the_clock_at_that_moment() -> TestResult {
    assert_eq!(
        clock_of("46000.5", DateSystem::Date1900)?,
        Clock::Fixed(46_000.5)
    );
    Ok(())
}

#[test]
fn now_reads_a_timestamp() -> TestResult {
    let system = DateSystem::Date1900;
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

/// The 1904 system counts from 1904-01-01, 1462 days after the zero of the 1900 system.
#[test]
fn a_timestamp_is_a_day_of_the_1904_system_in_a_workbook_of_that_system() -> TestResult {
    assert_eq!(
        clock_of("1970-01-01T12:00", DateSystem::Date1904)?,
        Clock::Fixed(24_107.5)
    );
    Ok(())
}

#[test]
fn a_timestamp_is_a_day_of_the_1900_system_in_a_workbook_of_that_system() -> TestResult {
    assert_eq!(
        clock_of("1970-01-01T12:00", DateSystem::Date1900)?,
        Clock::Fixed(25_569.5)
    );
    Ok(())
}

/// A serial is the one the workbook has, in either system.
#[test]
fn a_serial_is_the_same_in_the_1904_system() -> TestResult {
    assert_eq!(
        clock_of("46000.5", DateSystem::Date1904)?,
        Clock::Fixed(46_000.5)
    );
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
    Ok(())
}

/// The days that are no leap days are not days of the calendar.
#[test]
fn a_timestamp_of_a_leap_day_that_does_not_exist_is_refused() {
    for bad in ["1900-02-29", "2023-02-29", "2100-02-29"] {
        assert!(
            matches!(bad.parse::<Now>(), Err(Error::Now(_))),
            "{bad} is accepted"
        );
    }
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
    Ok(())
}

#[test]
fn a_time_of_a_negative_day_is_counted_from_the_start_of_that_day() -> TestResult {
    assert_eq!(
        serial_of("1903-12-31T18:00", DateSystem::Date1904)?,
        -1.0 + 0.75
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

/// The spellings of `now` that a manifest writes back unchanged.
const NOW_SPELLINGS: [&str; 5] = [
    r#""local""#,
    r#""utc""#,
    r#""+05:30""#,
    r#""2026-11-27T14:30:00""#,
    "46000.5",
];

#[test]
fn manifest_now_is_read_from_its_value() -> TestResult {
    for written in NOW_SPELLINGS {
        let manifest =
            Manifest::from_json(format!(r#"{{"version": 1, "now": {written}}}"#).as_bytes())?;
        assert!(manifest.now.is_some(), "{written}");
    }
    Ok(())
}

/// What a manifest writes is read back as the same manifest.
#[test]
fn manifest_now_is_read_back_as_the_same_manifest() -> TestResult {
    for written in NOW_SPELLINGS {
        let manifest =
            Manifest::from_json(format!(r#"{{"version": 1, "now": {written}}}"#).as_bytes())?;
        let json = manifest.to_json()?;
        assert_eq!(Manifest::from_json(json.as_bytes())?, manifest, "{written}");
    }
    Ok(())
}

#[test]
fn manifest_now_is_written_with_the_value_it_was_read_from() -> TestResult {
    for written in NOW_SPELLINGS {
        let manifest =
            Manifest::from_json(format!(r#"{{"version": 1, "now": {written}}}"#).as_bytes())?;
        let value: serde_json::Value = serde_json::from_str(&manifest.to_json()?)?;
        assert_eq!(
            value["now"],
            serde_json::from_str::<serde_json::Value>(written)?,
            "{written}"
        );
    }
    Ok(())
}

#[test]
fn a_manifest_without_now_has_none() -> TestResult {
    assert_eq!(Manifest::from_json(br#"{"version": 1}"#)?.now, None);
    Ok(())
}

#[test]
fn a_manifest_without_now_writes_none() -> TestResult {
    assert!(
        !Manifest::from_json(br#"{"version": 1}"#)?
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
            Manifest::from_json(format!(r#"{{"version": 1, "now": {read}}}"#).as_bytes())?;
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
fn manifest_refuses_a_now_that_does_not_read() {
    for text in [
        r#"{"version": 1, "now": "noon"}"#,
        r#"{"version": 1, "now": "+25:00"}"#,
        r#"{"version": 1, "now": true}"#,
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

#[test]
fn manifest_refuses_the_clock_key() {
    assert!(matches!(
        Manifest::from_json(br#"{"version": 1, "clock": "utc"}"#),
        Err(Error::Manifest(_))
    ));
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
        format!(r#"{{"version": 1, "outputs": {{"refs": ["S!A1"]}}{declared}}}"#).as_bytes(),
    )?;
    Ok(compile_at(&mut book, Some(&manifest), None, given)?.payload)
}

/// Nothing is resolved when compiling: the payload keeps the `now` it was given.
#[test]
fn payload_keeps_the_now_of_the_manifest() -> TestResult {
    for (declared, expected) in [
        (None, None),
        (Some(r#""utc""#), Some(Now::Utc)),
        (Some(r#""-03:00""#), Some(offset(-180))),
        (Some("46000.5"), Some(Now::Serial(46_000.5))),
    ] {
        let payload = compiled_with("NOW()", declared, None)?;
        assert_eq!(Manifest::from_json(&payload.manifest)?.now, expected);
    }
    Ok(())
}

/// The `now` given to the compiler wins over the one of the manifest.
#[test]
fn the_now_given_to_the_compiler_wins_over_the_one_of_the_manifest() -> TestResult {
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

/// Whether `serial` is the moment of the system, in UTC, moved `ahead` hours.
#[cfg(not(target_family = "wasm"))]
fn is_ahead(serial: f64, ahead: f64) -> Result<bool, Box<dyn std::error::Error>> {
    Ok((serial - utc_now()? - ahead / 24.0).abs() < 1e-3)
}

/// The value of `NOW()` that a run gives for a workbook compiled with the manifest that declares `declared` as `now`.
#[cfg(not(target_family = "wasm"))]
fn run_compiled_now(declared: Option<&str>) -> Result<f64, Box<dyn std::error::Error>> {
    run_value(
        &compiled_with("NOW()", declared, None)?,
        &RunOptions::default(),
    )
}

/// With no `now` a compiled workbook reads the local clock in each run.
#[cfg(not(target_family = "wasm"))]
#[test]
fn a_compiled_workbook_with_no_moment_reads_the_local_clock() -> TestResult {
    if !in_the_zone("a_compiled_workbook_with_no_moment_reads_the_local_clock")? {
        return Ok(());
    }
    assert!(is_ahead(run_compiled_now(None)?, 14.0)?);
    Ok(())
}

#[cfg(not(target_family = "wasm"))]
#[test]
fn a_compiled_workbook_with_the_local_clock_reads_it_in_each_run() -> TestResult {
    if !in_the_zone("a_compiled_workbook_with_the_local_clock_reads_it_in_each_run")? {
        return Ok(());
    }
    assert!(is_ahead(run_compiled_now(Some(r#""local""#))?, 14.0)?);
    Ok(())
}

#[cfg(not(target_family = "wasm"))]
#[test]
fn a_compiled_workbook_with_the_utc_clock_reads_it_in_each_run() -> TestResult {
    if !in_the_zone("a_compiled_workbook_with_the_utc_clock_reads_it_in_each_run")? {
        return Ok(());
    }
    assert!(is_ahead(run_compiled_now(Some(r#""utc""#))?, 0.0)?);
    Ok(())
}

#[cfg(not(target_family = "wasm"))]
#[test]
fn a_compiled_workbook_with_an_offset_reads_it_in_each_run() -> TestResult {
    if !in_the_zone("a_compiled_workbook_with_an_offset_reads_it_in_each_run")? {
        return Ok(());
    }
    assert!(is_ahead(run_compiled_now(Some(r#""+05:30""#))?, 5.5)?);
    Ok(())
}

/// A timestamp fixes the moment, whatever the zone and the offset that is written.
#[cfg(not(target_family = "wasm"))]
#[test]
fn a_compiled_timestamp_fixes_the_moment_whatever_the_zone_and_the_offset() -> TestResult {
    if !in_the_zone("a_compiled_timestamp_fixes_the_moment_whatever_the_zone_and_the_offset")? {
        return Ok(());
    }
    for declared in [r#""2026-11-27T14:30:00""#, r#""2026-11-27T14:30:00-05:00""#] {
        let payload = compiled_with("NOW()", Some(declared), None)?;
        let first = run_value(&payload, &RunOptions::default())?;
        assert!(
            (first - (46_353.0 + 14.5 / 24.0)).abs() < 1e-9,
            "{declared}"
        );
    }
    Ok(())
}

/// The moment that a timestamp fixes is the same in each run.
#[cfg(not(target_family = "wasm"))]
#[test]
fn a_compiled_timestamp_gives_the_same_moment_in_each_run() -> TestResult {
    if !in_the_zone("a_compiled_timestamp_gives_the_same_moment_in_each_run")? {
        return Ok(());
    }
    for declared in [r#""2026-11-27T14:30:00""#, r#""2026-11-27T14:30:00-05:00""#] {
        let payload = compiled_with("NOW()", Some(declared), None)?;
        let first = run_value(&payload, &RunOptions::default())?;
        assert_eq!(
            run_value(&payload, &RunOptions::default())?,
            first,
            "{declared}"
        );
    }
    Ok(())
}

#[cfg(not(target_family = "wasm"))]
#[test]
fn a_compiled_serial_date_fixes_the_moment() -> TestResult {
    if !in_the_zone("a_compiled_serial_date_fixes_the_moment")? {
        return Ok(());
    }
    assert_eq!(run_compiled_now(Some("46000.5"))?, 46_000.5);
    Ok(())
}

/// The moment that a run gives wins over the one of the manifest.
#[cfg(not(target_family = "wasm"))]
#[test]
fn the_moment_of_a_run_wins_over_the_one_of_the_manifest() -> TestResult {
    if !in_the_zone("the_moment_of_a_run_wins_over_the_one_of_the_manifest")? {
        return Ok(());
    }
    let payload = compiled_with("NOW()", Some("46000.5"), None)?;
    for (given, ahead) in [(Now::Utc, 0.0), (Now::Local, 14.0), (offset(-180), -3.0)] {
        let options = RunOptions {
            now: Some(given),
            ..RunOptions::default()
        };
        assert!(
            is_ahead(run_value(&payload, &options)?, ahead)?,
            "{given:?}"
        );
    }
    Ok(())
}

/// The compiled payload of a workbook of the 1904 system whose only formula is `TODAY()`, with the manifest that
/// declares the `now` `2023-03-15T12:00`.
fn compiled_today_of_the_1904_system()
-> Result<sheetrs_compile::Payload, Box<dyn std::error::Error>> {
    let mut book = workbook(&[("S", vec![("A1", formula("TODAY()"))])], &[], &[])?;
    book.set_date_system(DateSystem::Date1904);
    let manifest = Manifest::from_json(
        br#"{"version": 1, "outputs": {"refs": ["S!A1"]}, "now": "2023-03-15T12:00"}"#,
    )?;
    Ok(compile(&mut book, Some(&manifest), None)?.payload)
}

/// A timestamp of the manifest is a day of the date system of the workbook that is compiled.
#[test]
fn compiled_workbook_of_the_1904_system_takes_a_timestamp_in_its_system() -> TestResult {
    assert_eq!(
        run_value(
            &compiled_today_of_the_1904_system()?,
            &RunOptions::default()
        )?,
        45_000.0 - 1_462.0
    );
    Ok(())
}

/// A timestamp of a run is a day of the date system of the workbook as well.
#[test]
fn a_run_of_the_1904_system_takes_a_timestamp_in_its_system() -> TestResult {
    let later = RunOptions {
        now: Some("2023-03-16".parse()?),
        ..RunOptions::default()
    };
    assert_eq!(
        run_value(&compiled_today_of_the_1904_system()?, &later)?,
        45_001.0 - 1_462.0
    );
    Ok(())
}

/// A version that is not the current one is refused by the version, before the fields.
#[test]
fn manifest_refuses_a_version_that_is_not_the_current_one() {
    for version in [2, 3] {
        let text = format!(r#"{{"version": {version}}}"#);
        assert!(matches!(
            Manifest::from_json(text.as_bytes()),
            Err(Error::ManifestVersion(found)) if found == version
        ));
    }
}

#[test]
fn a_manifest_that_states_no_version_is_refused() {
    assert!(matches!(
        Manifest::from_json(br#"{"outputs": {"refs": ["S!A1"]}}"#),
        Err(Error::Manifest(text)) if text.contains("version")
    ));
}

fn book_with_defined_names() -> Result<Workbook, Box<dyn std::error::Error>> {
    workbook(
        &[("S", vec![("A1", num(2.0)), ("B1", formula("A1*10"))])],
        &[
            ("Rate", "S!$A$1"),
            ("Result", "S!$B$1"),
            ("Twice", "S!$A$1*2"),
        ],
        &[],
    )
}

fn run_with_the_names_of_the_book(manifest: &[u8]) -> Result<Values, Box<dyn std::error::Error>> {
    let mut book = book_with_defined_names()?;
    let compiled = compile(&mut book, Some(&Manifest::from_json(manifest)?), None)?;
    let mut program = Program::load(&compiled.payload)?;
    let inputs = Values(vec![("Rate".to_owned(), Data::Cell(number(5.0)))]);
    Ok(program.run(&inputs, &clock())?)
}

#[test]
fn an_input_and_an_output_that_name_the_workbook_take_its_cell() -> TestResult {
    let outputs = run_with_the_names_of_the_book(
        br#"{"version": 1, "inputs": {"names": ["Rate"]}, "outputs": {"names": ["Result"]}}"#,
    )?;
    assert_eq!(
        outputs.0,
        vec![("Result".to_owned(), Data::Cell(number(50.0)))]
    );
    Ok(())
}

#[test]
fn a_name_of_the_workbook_resolves_to_the_reference_that_the_compiled_form_states() -> TestResult {
    let mut book = book_with_defined_names()?;
    let manifest = Manifest::from_json(
        br#"{"version": 1, "inputs": {"names": ["Rate"]}, "outputs": {"names": ["Result"]}}"#,
    )?;
    let compiled = compile(&mut book, Some(&manifest), None)?;
    let stated = Program::load(&compiled.payload)?.manifest().to_json()?;
    assert!(
        stated.contains(r#""Rate": "S!A1""#) && stated.contains(r#""Result": "S!B1""#),
        "{stated}"
    );
    Ok(())
}

#[test]
fn an_entry_with_a_reference_keeps_it_and_takes_its_name_as_an_alias() -> TestResult {
    let manifest = Manifest::from_json(
        br#"{"version": 1, "inputs": {"aliases": {"price": "S!A1"}}, "outputs": {"aliases": {"total": "S!B1"}}}"#,
    )?;
    let compiled = compile(&mut book_with_defined_names()?, Some(&manifest), None)?;
    let inputs = Values(vec![("price".to_owned(), Data::Cell(number(5.0)))]);
    let outputs = Program::load(&compiled.payload)?.run(&inputs, &clock())?;
    assert_eq!(
        outputs.0,
        vec![("total".to_owned(), Data::Cell(number(50.0)))]
    );
    Ok(())
}

fn reference_stated_for(
    book: &mut Workbook,
    entry: &str,
) -> Result<String, Box<dyn std::error::Error>> {
    let manifest = Manifest::from_json(
        format!(r#"{{"version": 1, "inputs": {{"names": ["{entry}"]}}}}"#).as_bytes(),
    )?;
    let compiled = compile(book, Some(&manifest), None)?;
    let program = Program::load(&compiled.payload)?;
    let places = program.manifest().inputs.places()?;
    Ok(places[0].1.to_string())
}

#[test]
fn a_name_that_stands_for_a_range_gives_the_range() -> TestResult {
    let mut book = workbook(
        &[("S", vec![("A1", num(1.0)), ("B2", num(2.0))])],
        &[("Block", "S!$B$2:$A$1")],
        &[],
    )?;
    assert_eq!(reference_stated_for(&mut book, "Block")?, "S!A1:B2");
    Ok(())
}

#[test]
fn a_name_that_stands_for_a_cell_of_a_sheet_with_a_space_gives_the_quoted_sheet() -> TestResult {
    let mut book = workbook(
        &[("My Sheet", vec![("A1", num(1.0))])],
        &[("Quoted", "'My Sheet'!$A$1")],
        &[],
    )?;
    assert_eq!(reference_stated_for(&mut book, "Quoted")?, "'My Sheet'!A1");
    Ok(())
}

#[test]
fn a_name_is_found_without_regard_to_case() -> TestResult {
    let mut book = book_with_defined_names()?;
    assert_eq!(reference_stated_for(&mut book, "rate")?, "S!A1");
    Ok(())
}

#[test]
fn a_name_of_a_sheet_does_not_hide_the_name_of_the_workbook() -> TestResult {
    let mut book = book_with_defined_names()?;
    book.define_name(sheetrs_core::NamedExpression {
        name: "Rate".to_owned(),
        scope: Some(0),
        expression: "S!$B$1".to_owned(),
        base: sheetrs_core::CellPos { row: 0, col: 0 },
        base_sheet: 0,
        hidden: false,
    });
    assert_eq!(reference_stated_for(&mut book, "Rate")?, "S!A1");
    Ok(())
}

#[test]
fn an_alias_may_be_the_name_of_a_sheet_that_is_not_one_of_the_workbook() -> TestResult {
    let mut book = book_with_defined_names()?;
    book.define_name(sheetrs_core::NamedExpression {
        name: "Local".to_owned(),
        scope: Some(0),
        expression: "S!$B$1".to_owned(),
        base: sheetrs_core::CellPos { row: 0, col: 0 },
        base_sheet: 0,
        hidden: false,
    });
    let manifest =
        Manifest::from_json(br#"{"version": 1, "inputs": {"aliases": {"local": "S!A1"}}}"#)?;
    let compiled = compile(&mut book, Some(&manifest), None)?;
    let program = Program::load(&compiled.payload)?;
    let places = program.manifest().inputs.places()?;
    assert_eq!(places[0].0, Some("local"));
    Ok(())
}

#[test]
fn a_name_that_is_not_one_cell_or_one_range_of_one_sheet_is_refused() -> TestResult {
    for (name, expression) in [
        ("Column", "S!$A:$A"),
        ("Row", "S!$1:$1"),
        ("Sheets", "S:T!$A$1"),
        ("Missing", "Nope!$A$1"),
        ("Alias", "Rate"),
        ("Number", "5"),
    ] {
        let mut book = workbook(
            &[("S", vec![("A1", num(1.0))]), ("T", vec![("A1", num(2.0))])],
            &[("Rate", "S!$A$1"), (name, expression)],
            &[],
        )?;
        let manifest = Manifest::from_json(
            format!(r#"{{"version": 1, "inputs": {{"names": ["{name}"]}}}}"#).as_bytes(),
        )?;
        assert!(
            matches!(
                compile(&mut book, Some(&manifest), None),
                Err(Error::Manifest(ref text)) if text.contains(name)
            ),
            "{name}"
        );
    }
    Ok(())
}

#[test]
fn the_entry_points_of_a_run_of_a_workbook_resolve_the_names_of_the_manifest() -> TestResult {
    let manifest = Manifest::from_json(
        br#"{"version": 1, "inputs": {"names": ["Rate"]}, "outputs": {"names": ["Result"]}}"#,
    )?;
    let inputs = Values(vec![("Rate".to_owned(), Data::Cell(number(5.0)))]);
    let (book, _) =
        sheetrs_compile::run_workbook(&manifest, book_with_defined_names()?, &inputs, &clock())?;
    assert_eq!(
        sheetrs_compile::read_outputs(&manifest, &book)?.0,
        vec![("Result".to_owned(), Data::Cell(number(50.0)))]
    );
    Ok(())
}

#[test]
fn a_name_that_the_workbook_does_not_define_is_refused() -> TestResult {
    let mut book = book_with_defined_names()?;
    let manifest = Manifest::from_json(br#"{"version": 1, "outputs": {"names": ["Missing"]}}"#)?;
    assert!(matches!(
        compile(&mut book, Some(&manifest), None),
        Err(Error::Manifest(text)) if text.contains("Missing")
    ));
    Ok(())
}

#[test]
fn a_name_of_the_workbook_that_is_not_a_cell_or_a_range_is_refused() -> TestResult {
    let mut book = book_with_defined_names()?;
    let manifest = Manifest::from_json(br#"{"version": 1, "inputs": {"names": ["Twice"]}}"#)?;
    assert!(matches!(
        compile(&mut book, Some(&manifest), None),
        Err(Error::Manifest(text)) if text.contains("Twice")
    ));
    Ok(())
}

#[test]
fn an_alias_that_is_a_name_of_the_workbook_is_refused() -> TestResult {
    let mut book = book_with_defined_names()?;
    let manifest =
        Manifest::from_json(br#"{"version": 1, "inputs": {"aliases": {"rate": "S!B1"}}}"#)?;
    assert!(matches!(
        compile(&mut book, Some(&manifest), None),
        Err(Error::Manifest(text)) if text.contains("alias") && text.contains("rate")
    ));
    Ok(())
}

#[test]
fn a_name_states_its_definition_in_the_compiled_form() -> TestResult {
    let mut book = book_with_defined_names()?;
    let manifest = Manifest::from_json(br#"{"version": 1, "inputs": {"names": ["Rate"]}}"#)?;
    let compiled = compile(&mut book, Some(&manifest), None)?;
    let stated = Program::load(&compiled.payload)?.manifest().to_json()?;
    assert!(
        stated.contains(r#""names": {"#) && stated.contains(r#""Rate": "S!A1""#),
        "{stated}"
    );
    Ok(())
}

#[test]
fn the_manifest_that_a_compiled_form_states_is_read_back() -> TestResult {
    let manifest = Manifest::from_json(
        br#"{"version": 1, "inputs": {"names": ["Rate"]}, "outputs": {"names": ["Result"], "aliases": {"echo": "S!A1"}}}"#,
    )?;
    let compiled = compile(&mut book_with_defined_names()?, Some(&manifest), None)?;
    let stated = Program::load(&compiled.payload)?.manifest().clone();
    let again = compile(&mut book_with_defined_names()?, Some(&stated), None)?;
    assert_eq!(Program::load(&again.payload)?.manifest(), &stated);
    Ok(())
}

#[test]
fn a_definition_that_is_not_the_one_of_the_workbook_is_refused() -> TestResult {
    let mut book = book_with_defined_names()?;
    let manifest =
        Manifest::from_json(br#"{"version": 1, "inputs": {"names": {"Rate": "S!B1"}}}"#)?;
    assert!(matches!(
        compile(&mut book, Some(&manifest), None),
        Err(Error::Manifest(text)) if text.contains("Rate") && text.contains("S!B1")
    ));
    Ok(())
}

#[test]
fn a_name_listed_twice_with_another_case_is_refused() {
    assert!(matches!(
        Manifest::from_json(br#"{"version": 1, "inputs": {"names": ["Rate", "RATE"]}}"#),
        Err(Error::Duplicate(name)) if name == "RATE"
    ));
}

#[test]
fn a_name_and_a_reference_of_the_same_cell_are_both_entries() -> TestResult {
    let manifest =
        Manifest::from_json(br#"{"version": 1, "inputs": {"names": ["Rate"], "refs": ["S!A1"]}}"#)?;
    let resolved = manifest.resolve(&book_with_defined_names()?)?;
    let keys: Vec<Option<&str>> = resolved
        .inputs
        .places()?
        .iter()
        .map(|(name, _)| *name)
        .collect();
    assert_eq!(keys, vec![Some("Rate"), None]);
    Ok(())
}

#[test]
fn a_name_with_an_empty_object_of_definitions_is_no_name() -> TestResult {
    let manifest = Manifest::from_json(br#"{"version": 1, "inputs": {"names": {}}}"#)?;
    assert_eq!(manifest.inputs, Entries::default());
    Ok(())
}

#[test]
fn a_definition_that_differs_from_the_one_of_the_workbook_only_in_how_it_is_written_is_read()
-> TestResult {
    let manifest =
        Manifest::from_json(br#"{"version": 1, "inputs": {"names": {"Rate": "s!a1"}}}"#)?;
    let resolved = manifest.resolve(&book_with_defined_names()?)?;
    assert_eq!(resolved.inputs.places()?[0].1.to_string(), "S!A1");
    Ok(())
}

#[test]
fn a_definition_of_a_name_that_the_workbook_does_not_have_is_refused() -> TestResult {
    let manifest =
        Manifest::from_json(br#"{"version": 1, "inputs": {"names": {"Gone": "S!A1"}}}"#)?;
    assert!(matches!(
        manifest.resolve(&book_with_defined_names()?),
        Err(Error::Manifest(text)) if text.contains("Gone")
    ));
    Ok(())
}

#[test]
fn the_places_of_a_manifest_are_the_names_then_the_references_then_the_aliases() -> TestResult {
    let manifest = Manifest::from_json(
        br#"{"version": 1, "inputs": {"aliases": {"z": "S!A3"}, "refs": ["S!A2"], "names": ["Rate"]}}"#,
    )?;
    let resolved = manifest.resolve(&book_with_defined_names()?)?;
    let keys: Vec<Option<&str>> = resolved
        .inputs
        .places()?
        .iter()
        .map(|(name, _)| *name)
        .collect();
    assert_eq!(keys, vec![Some("Rate"), None, Some("z")]);
    Ok(())
}

#[test]
fn a_manifest_that_lists_a_name_without_the_workbook_has_no_places() -> TestResult {
    let manifest = Manifest::from_json(br#"{"version": 1, "inputs": {"names": ["Rate"]}}"#)?;
    assert!(matches!(manifest.inputs.places(), Err(Error::Manifest(_))));
    Ok(())
}

#[test]
fn an_alias_written_twice_is_refused() {
    assert!(matches!(
        Manifest::from_json(br#"{"version": 1, "inputs": {"aliases": {"x": "S!A1", "x": "S!A2"}}}"#),
        Err(Error::Manifest(text)) if text.contains("twice")
    ));
}

#[test]
fn a_reference_that_is_listed_twice_is_refused() {
    for text in [
        r#"{"version": 1, "inputs": {"refs": ["S!A1", "S!A1"]}}"#,
        r#"{"version": 1, "inputs": {"names": ["x"], "aliases": {"x": "S!A1"}}}"#,
    ] {
        assert!(matches!(
            Manifest::from_json(text.as_bytes()),
            Err(Error::Duplicate(_))
        ));
    }
}

#[test]
fn manifest_refuses_a_field_it_does_not_define() {
    assert!(matches!(
        Manifest::from_json(br#"{"version": 1, "extra": 1}"#),
        Err(Error::Manifest(_))
    ));
}

#[test]
fn manifest_refuses_a_reference_without_a_sheet() {
    assert!(matches!(
        Manifest::from_json(br#"{"version": 1, "inputs": {"refs": ["A1"]}}"#),
        Err(Error::Reference(_))
    ));
}

#[test]
fn manifest_refuses_two_inputs_with_the_same_name() {
    assert!(matches!(
        Manifest::from_json(
            br#"{"version": 1, "inputs": {"names": ["x"], "aliases": {"x": "S!A2"}}}"#
        ),
        Err(Error::Duplicate(_))
    ));
}

/// The original model, the one decoded, the bytes and the counts of encoding.
type RoundTrip = (Workbook, Workbook, Vec<u8>, sheetrs_compile::Counts);

/// The model of [`model`] encoded without pruning, with the bytes and the counts, and decoded again.
fn round_trip() -> Result<RoundTrip, Box<dyn std::error::Error>> {
    let original = model()?;
    let (bytes, counts) = encode(&original, None)?;
    let decoded = decode(&bytes)?;
    Ok((original, decoded, bytes, counts))
}

#[test]
fn encoding_without_pruning_keeps_every_cell() -> TestResult {
    let (_, _, _, counts) = round_trip()?;
    assert_eq!(counts.cells, counts.kept);
    Ok(())
}

#[test]
fn a_model_is_decoded_with_its_sheets() -> TestResult {
    let (original, decoded, _, _) = round_trip()?;
    assert_eq!(decoded.sheets().count(), original.sheets().count());
    for (a, b) in original.sheets().zip(decoded.sheets()) {
        assert_eq!(a.name(), b.name());
    }
    Ok(())
}

#[test]
fn a_model_is_decoded_with_the_places_of_its_cells() -> TestResult {
    let (original, decoded, _, _) = round_trip()?;
    for (a, b) in original.sheets().zip(decoded.sheets()) {
        let mut left: Vec<_> = a.cells_by_column().map(|(pos, _)| pos).collect();
        let mut right: Vec<_> = b.cells_by_column().map(|(pos, _)| pos).collect();
        left.sort_by_key(|pos| (pos.col, pos.row));
        right.sort_by_key(|pos| (pos.col, pos.row));
        assert_eq!(left, right, "{}", a.name());
    }
    Ok(())
}

#[test]
fn a_model_is_decoded_with_the_values_of_its_cells() -> TestResult {
    let (original, decoded, _, _) = round_trip()?;
    for (a, b) in original.sheets().zip(decoded.sheets()) {
        let mut left: Vec<_> = a.cells_by_column().collect();
        let mut right: Vec<_> = b.cells_by_column().collect();
        left.sort_by_key(|(pos, _)| (pos.col, pos.row));
        right.sort_by_key(|(pos, _)| (pos.col, pos.row));
        for ((p, x), (_, y)) in left.iter().zip(&right) {
            assert_eq!(x.value, y.value, "{} {p:?}", a.name());
        }
    }
    Ok(())
}

#[test]
fn a_model_is_decoded_with_the_formulas_of_its_cells() -> TestResult {
    let (original, decoded, _, _) = round_trip()?;
    for (a, b) in original.sheets().zip(decoded.sheets()) {
        let mut left: Vec<_> = a.cells_by_column().collect();
        let mut right: Vec<_> = b.cells_by_column().collect();
        left.sort_by_key(|(pos, _)| (pos.col, pos.row));
        right.sort_by_key(|(pos, _)| (pos.col, pos.row));
        for ((p, x), (_, y)) in left.iter().zip(&right) {
            assert_eq!(x.formula, y.formula, "{} {p:?}", a.name());
        }
    }
    Ok(())
}

#[test]
fn a_model_is_decoded_with_its_array_formulas() -> TestResult {
    let (original, decoded, _, _) = round_trip()?;
    for (a, b) in original.sheets().zip(decoded.sheets()) {
        assert_eq!(a.array_areas(), b.array_areas(), "{}", a.name());
    }
    Ok(())
}

#[test]
fn a_model_is_decoded_with_its_names() -> TestResult {
    let (original, decoded, _, _) = round_trip()?;
    assert_eq!(decoded.names(), original.names());
    Ok(())
}

#[test]
fn encoding_what_was_decoded_gives_the_same_bytes() -> TestResult {
    let (_, decoded, bytes, _) = round_trip()?;
    assert_eq!(encode(&decoded, None)?.0, bytes);
    Ok(())
}

/// The inputs of the run that sets the range `Data!A1:A3` to 1, 2 and 4 and the cell `Data!B1` to 2, and the outputs
/// that the compiled workbook of [`model`] gives for them.
fn run_of_the_model() -> Result<Values, Box<dyn std::error::Error>> {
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
    Ok(program.run(&inputs, &clock())?)
}

/// The sum of 1, 2 and 4, that sum times the rate 2, and the text that says it is not over 20: a range is a table.
#[test]
fn a_run_gives_no_scalar_for_a_range_output() -> TestResult {
    assert_eq!(scalar(&run_of_the_model()?, "Calc!A1"), None);
    Ok(())
}

#[test]
fn a_run_gives_a_range_output_as_a_table() -> TestResult {
    let outputs = run_of_the_model()?;
    assert_eq!(
        table(&outputs, "Calc!A1:A3"),
        Some(vec![
            vec![number(7.0)],
            vec![number(14.0)],
            vec![Scalar::Text("low".to_owned())]
        ])
    );
    Ok(())
}

#[test]
fn a_run_gives_the_error_of_a_formula_as_an_output() -> TestResult {
    assert_eq!(
        scalar(&run_of_the_model()?, "Calc!B1"),
        Some(Scalar::Error("#DIV/0!".to_owned()))
    );
    Ok(())
}

#[test]
fn a_run_gives_a_cell_output_calculated_from_its_inputs() -> TestResult {
    assert_eq!(scalar(&run_of_the_model()?, "Calc!B3"), Some(number(14.0)));
    Ok(())
}

#[test]
fn a_run_gives_the_cells_of_an_array_formula_as_a_table() -> TestResult {
    assert_eq!(
        table(&run_of_the_model()?, "Calc!D1:D3"),
        Some(vec![
            vec![number(2.0)],
            vec![number(4.0)],
            vec![number(8.0)]
        ])
    );
    Ok(())
}

/// The workbook of [`model`] compiled with the manifest that declares the outputs `Calc!A2` and the inputs `Data!B1` and
/// `Data!A1:A3`, and the cells that it keeps.
fn declared_compilation() -> Result<sheetrs_compile::Compiled, Box<dyn std::error::Error>> {
    let mut original = model()?;
    let manifest = Manifest::from_json(
        br#"{"version": 1, "inputs": {"aliases": {"base_rate": "Data!B1", "values": "Data!A1:A3"}},
             "outputs": {"aliases": {"scaled": "Calc!A2"}}}"#,
    )?;
    Ok(compile(&mut original, Some(&manifest), None)?)
}

/// Whether `kept` holds `cell` of `sheet`.
fn holds(kept: &Workbook, sheet: &str, cell: &str) -> bool {
    kept.sheet(sheet)
        .and_then(|view| view.get(at(cell).expect("cell")))
        .is_some()
}

#[test]
fn declared_outputs_keep_the_output_and_what_it_reads() -> TestResult {
    let kept = sheetrs_compile::workbook_of(&declared_compilation()?.payload)?;
    for (sheet, cell) in [("Calc", "A2"), ("Calc", "A1"), ("Data", "A3")] {
        assert!(holds(&kept, sheet, cell), "{sheet}!{cell}");
    }
    Ok(())
}

#[test]
fn declared_outputs_keep_the_declared_inputs() -> TestResult {
    let kept = sheetrs_compile::workbook_of(&declared_compilation()?.payload)?;
    assert!(holds(&kept, "Data", "B1"));
    Ok(())
}

#[test]
fn declared_outputs_prune_the_presentation() -> TestResult {
    let kept = sheetrs_compile::workbook_of(&declared_compilation()?.payload)?;
    for (sheet, cell) in [("Data", "C1"), ("Data", "D5")] {
        assert!(!holds(&kept, sheet, cell), "{sheet}!{cell}");
    }
    Ok(())
}

#[test]
fn declared_outputs_prune_the_other_formulas() -> TestResult {
    let kept = sheetrs_compile::workbook_of(&declared_compilation()?.payload)?;
    for (sheet, cell) in [("Calc", "B3"), ("Calc", "D1")] {
        assert!(!holds(&kept, sheet, cell), "{sheet}!{cell}");
    }
    Ok(())
}

#[test]
fn declared_outputs_report_fewer_cells_kept_than_the_workbook_has() -> TestResult {
    let compiled = declared_compilation()?;
    assert!(compiled.report.counts.kept < compiled.report.counts.cells);
    Ok(())
}

#[test]
fn declared_outputs_drop_the_sheet_nothing_reads() -> TestResult {
    let kept = sheetrs_compile::workbook_of(&declared_compilation()?.payload)?;
    assert!(kept.sheet("Notes").is_none());
    Ok(())
}

#[test]
fn declared_outputs_keep_the_sheets_that_something_reads() -> TestResult {
    let kept = sheetrs_compile::workbook_of(&declared_compilation()?.payload)?;
    assert_eq!(kept.sheets().count(), 2);
    Ok(())
}

#[test]
fn an_input_answers_to_its_name() -> TestResult {
    let mut program = Program::load(&declared_compilation()?.payload)?;
    let mut inputs = Values::default();
    inputs
        .0
        .push(("base_rate".to_owned(), Data::Cell(number(3.0))));
    let outputs = program.run(&inputs, &clock())?;
    assert_eq!(scalar(&outputs, "scaled"), Some(number(181.5)));
    Ok(())
}

#[test]
fn an_input_answers_to_its_reference() -> TestResult {
    let mut program = Program::load(&declared_compilation()?.payload)?;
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

/// Whether the compiled workbook of [`model`], with the detected manifest, keeps `cell` of `sheet`.
fn detected_compilation_keeps(sheet: &str, cell: &str) -> Result<bool, Box<dyn std::error::Error>> {
    let compiled = compile(&mut model()?, None, None)?;
    let kept = sheetrs_compile::workbook_of(&compiled.payload)?;
    Ok(kept
        .sheet(sheet)
        .and_then(|view| view.get(at(cell).expect("cell")))
        .is_some())
}

#[test]
fn detected_outputs_keep_what_they_read() -> TestResult {
    for (sheet, cell) in [
        ("Data", "A1"),
        ("Data", "B1"),
        ("Calc", "B2"),
        ("Calc", "B3"),
    ] {
        assert!(detected_compilation_keeps(sheet, cell)?, "{sheet}!{cell}");
    }
    Ok(())
}

#[test]
fn detected_outputs_prune_what_only_presents() -> TestResult {
    for (sheet, cell) in [("Data", "C1"), ("Data", "D5")] {
        assert!(!detected_compilation_keeps(sheet, cell)?, "{sheet}!{cell}");
    }
    Ok(())
}

#[test]
fn detected_outputs_report_fewer_cells_kept_than_the_workbook_has() -> TestResult {
    let compiled = compile(&mut model()?, None, None)?;
    assert!(compiled.report.counts.kept < compiled.report.counts.cells);
    Ok(())
}

#[test]
fn detected_outputs_drop_the_sheet_nothing_reads() -> TestResult {
    let compiled = compile(&mut model()?, None, None)?;
    let kept = sheetrs_compile::workbook_of(&compiled.payload)?;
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
    Ok(())
}

#[test]
fn a_run_without_the_dropped_middle_sheet_gives_the_value_it_defines() -> TestResult {
    let compiled = compile(&mut three("In!A1*2")?, None, None)?;
    let mut program = Program::load(&compiled.payload)?;
    let inputs = Values(vec![("In!A1".to_owned(), Data::Cell(number(4.0)))]);
    assert_eq!(
        scalar(&program.run(&inputs, &clock())?, "Out!A1"),
        Some(number(8.0))
    );
    Ok(())
}

/// The workbook of [`three`] with a name `Local` on `Out` that reads `In` and one on `Mid` that reads `Mid`, compiled.
fn compiled_with_local_names() -> Result<sheetrs_compile::Compiled, Box<dyn std::error::Error>> {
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
            base: sheetrs_core::CellPos { row: 0, col: 0 },
            base_sheet: 0,
            hidden: false,
        });
    }
    Ok(compile(&mut book, None, None)?)
}

/// The name of `Out` follows its sheet to the second place; the one of `Mid` goes with it.
#[test]
fn the_names_of_a_dropped_sheet_are_dropped_with_it() -> TestResult {
    let kept = sheetrs_compile::workbook_of(&compiled_with_local_names()?.payload)?;
    assert_eq!(kept.names().len(), 1);
    Ok(())
}

#[test]
fn the_name_of_a_kept_sheet_follows_it_to_its_new_place() -> TestResult {
    let kept = sheetrs_compile::workbook_of(&compiled_with_local_names()?.payload)?;
    assert_eq!(kept.names()[0].scope, Some(1));
    Ok(())
}

#[test]
fn a_run_without_the_names_of_a_dropped_sheet_gives_the_value_it_defines() -> TestResult {
    let mut program = Program::load(&compiled_with_local_names()?.payload)?;
    let inputs = Values(vec![("In!A1".to_owned(), Data::Cell(number(3.0)))]);
    assert_eq!(
        scalar(&program.run(&inputs, &clock())?, "Out!A1"),
        Some(number(9.0))
    );
    Ok(())
}

/// The workbook whose `Res!A1` sums `A1` of the sheets `S1` to `S3`, compiled with `Res!A1` as the output.
fn compiled_range_of_sheets() -> Result<sheetrs_compile::Compiled, Box<dyn std::error::Error>> {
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
    let manifest = Manifest::from_json(br#"{"version": 1, "outputs": {"refs": ["Res!A1"]}}"#)?;
    Ok(compile(&mut book, Some(&manifest), None)?)
}

#[test]
fn a_range_of_sheets_keeps_the_sheets_between_its_ends() -> TestResult {
    let kept = sheetrs_compile::workbook_of(&compiled_range_of_sheets()?.payload)?;
    assert_eq!(kept.sheets().count(), 4);
    Ok(())
}

#[test]
fn a_range_of_sheets_sums_the_sheets_between_its_ends() -> TestResult {
    let mut program = Program::load(&compiled_range_of_sheets()?.payload)?;
    assert_eq!(
        scalar(&program.run(&Values::default(), &clock())?, "Res!A1"),
        Some(number(6.0))
    );
    Ok(())
}

/// The compiled workbook of three sheets whose `S1!A1` is the formula `call`.
fn compiled_counting(call: &str) -> Result<sheetrs_compile::Compiled, Box<dyn std::error::Error>> {
    let mut book = workbook(
        &[
            ("S1", vec![("A1", formula(call))]),
            ("S2", vec![("A1", num(2.0))]),
            ("S3", vec![("A1", num(3.0))]),
        ],
        &[],
        &[],
    )?;
    Ok(compile(&mut book, None, None)?)
}

#[test]
fn a_call_that_counts_the_sheets_keeps_all_of_them() -> TestResult {
    let compiled = compiled_counting("_xlfn.SHEETS()")?;
    let kept = sheetrs_compile::workbook_of(&compiled.payload)?;
    assert_eq!(kept.sheets().count(), 3);
    Ok(())
}

#[test]
fn a_call_that_counts_the_sheets_gives_their_number() -> TestResult {
    let mut program = Program::load(&compiled_counting("_xlfn.SHEETS()")?.payload)?;
    assert_eq!(
        scalar(&program.run(&Values::default(), &clock())?, "S1!A1"),
        Some(number(3.0))
    );
    Ok(())
}

/// `SHEETS` with a reference counts the sheets of the reference, which stay: `S3` is read by nothing and counted by
/// nothing, so it goes.
#[test]
fn a_call_that_counts_the_sheets_of_a_reference_keeps_those_sheets_only() -> TestResult {
    let compiled = compiled_counting("_xlfn.SHEETS(S2!A1)")?;
    let kept = sheetrs_compile::workbook_of(&compiled.payload)?;
    let names: Vec<_> = kept.sheets().map(|view| view.name().to_owned()).collect();
    assert_eq!(names, ["S1", "S2"]);
    Ok(())
}

#[test]
fn a_call_that_counts_the_sheets_of_a_reference_gives_their_number() -> TestResult {
    let mut program = Program::load(&compiled_counting("_xlfn.SHEETS(S2!A1)")?.payload)?;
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

/// The compiled workbook of [`probes`] whose formulas `first` and `second` look at the formula of `B1`, with the
/// outputs `S!A1:A2`.
fn compiled_probes(
    first: &str,
    second: &str,
) -> Result<sheetrs_compile::Compiled, Box<dyn std::error::Error>> {
    let manifest = Manifest::from_json(br#"{"version": 1, "outputs": {"refs": ["S!A1:A2"]}}"#)?;
    Ok(compile(&mut probes(first, second)?, Some(&manifest), None)?)
}

/// The spellings of the probes in XLSX and in ODS.
const PROBE_SPELLINGS: [(&str, &str); 2] = [
    ("_xlfn.ISFORMULA(B1)", "_xlfn.FORMULATEXT(B1)"),
    ("_xlfn.isformula(B1)", "_xlfn.formulatext( B1 )"),
];

/// The probed cell stays with its formula.
#[test]
fn a_formula_probe_keeps_the_probed_cell_with_its_formula() -> TestResult {
    for (first, second) in PROBE_SPELLINGS {
        let kept = sheetrs_compile::workbook_of(&compiled_probes(first, second)?.payload)?;
        let probed = kept
            .sheet("S")
            .and_then(|view| view.get(at("B1").expect("cell")))
            .map(|cell| cell.formula.is_some());
        assert_eq!(probed, Some(true), "{first}");
    }
    Ok(())
}

/// What the probed formula reads goes, and so does the sheet nothing names.
#[test]
fn a_formula_probe_drops_what_the_probed_formula_reads() -> TestResult {
    for (first, second) in PROBE_SPELLINGS {
        let kept = sheetrs_compile::workbook_of(&compiled_probes(first, second)?.payload)?;
        assert!(
            kept.sheet("S")
                .and_then(|view| view.get(at("C1").expect("cell")))
                .is_none(),
            "{first}"
        );
    }
    Ok(())
}

#[test]
fn a_formula_probe_drops_the_sheet_nothing_names() -> TestResult {
    for (first, second) in PROBE_SPELLINGS {
        let kept = sheetrs_compile::workbook_of(&compiled_probes(first, second)?.payload)?;
        assert!(kept.sheet("T").is_none(), "{first}");
    }
    Ok(())
}

#[test]
fn a_formula_probe_gives_no_warning() -> TestResult {
    for (first, second) in PROBE_SPELLINGS {
        assert!(
            compiled_probes(first, second)?.report.warnings.is_empty(),
            "{first}"
        );
    }
    Ok(())
}

#[test]
fn a_formula_probe_gives_the_result_that_the_probe_defines() -> TestResult {
    for (first, second) in PROBE_SPELLINGS {
        let mut program = Program::load(&compiled_probes(first, second)?.payload)?;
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

/// The calls that name a sheet only for the place of its cells, and what each adds to `Data!A1`.
const PLACE_CALLS: [(&str, f64); 4] = [
    ("ROWS(Aux!A1:A10)", 110.0),
    ("COLUMNS(Aux!A1:C1)", 103.0),
    ("ROW(Aux!A4)", 104.0),
    ("COLUMN(Aux!D1)", 104.0),
];

/// The compilation of a workbook whose `Out!A1` is `call` plus `Data!A1`, with `Aux` named only by `call`.
fn compiled_with_a_place_call(
    call: &str,
) -> Result<sheetrs_compile::Compiled, Box<dyn std::error::Error>> {
    let mut book = workbook(
        &[
            ("Out", vec![("A1", formula(&format!("{call}+Data!A1")))]),
            ("Data", vec![("A1", num(100.0))]),
            ("Aux", vec![("A1", text("x"))]),
        ],
        &[],
        &[],
    )?;
    Ok(compile(&mut book, None, None)?)
}

/// A sheet that a formula names only for the place of its cells is not read, and stays: it is
/// after the last sheet that a value is read from.
#[test]
fn sheet_named_only_for_its_place_stays() -> TestResult {
    for (call, _) in PLACE_CALLS {
        let kept = sheetrs_compile::workbook_of(&compiled_with_a_place_call(call)?.payload)?;
        assert_eq!(kept.sheets().count(), 3, "{call}");
    }
    Ok(())
}

#[test]
fn sheet_named_only_for_its_place_gives_the_value_it_defines() -> TestResult {
    for (call, want) in PLACE_CALLS {
        let mut program = Program::load(&compiled_with_a_place_call(call)?.payload)?;
        assert_eq!(
            scalar(&program.run(&Values::default(), &clock())?, "Out!A1"),
            Some(number(want)),
            "{call}"
        );
    }
    Ok(())
}

/// The compiled workbook whose `S!A1` reads the name `Probe`, which looks at the formula of `S!B1`, with `S!A1` as the
/// output.
fn compiled_with_a_probing_name() -> Result<sheetrs_compile::Compiled, Box<dyn std::error::Error>> {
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
    let manifest = Manifest::from_json(br#"{"version": 1, "outputs": {"refs": ["S!A1"]}}"#)?;
    Ok(compile(&mut book, Some(&manifest), None)?)
}

/// A defined name that looks at formulas cannot be followed to the cells it names.
#[test]
fn a_name_that_probes_formulas_keeps_every_cell() -> TestResult {
    let compiled = compiled_with_a_probing_name()?;
    assert_eq!(compiled.report.counts.kept, compiled.report.counts.cells);
    Ok(())
}

#[test]
fn a_name_that_probes_formulas_warns() -> TestResult {
    assert!(
        compiled_with_a_probing_name()?
            .report
            .warnings
            .iter()
            .any(|warning| warning.contains("ISFORMULA"))
    );
    Ok(())
}

#[test]
fn a_name_that_probes_formulas_gives_the_value_it_defines() -> TestResult {
    let mut program = Program::load(&compiled_with_a_probing_name()?.payload)?;
    assert_eq!(
        scalar(&program.run(&Values::default(), &clock())?, "S!A1"),
        Some(Scalar::Bool(true))
    );
    Ok(())
}

/// A name that counts the sheets keeps them.
#[test]
fn a_name_that_counts_the_sheets_keeps_them() -> TestResult {
    let mut book = workbook(
        &[
            ("S", vec![("A1", formula("Count"))]),
            ("T", vec![("A1", num(1.0))]),
            ("U", vec![("A1", num(1.0))]),
        ],
        &[("Count", "_xlfn.SHEETS()")],
        &[],
    )?;
    let manifest = Manifest::from_json(br#"{"version": 1, "outputs": {"refs": ["S!A1"]}}"#)?;
    let compiled = compile(&mut book, Some(&manifest), None)?;
    assert_eq!(
        sheetrs_compile::workbook_of(&compiled.payload)?
            .sheets()
            .count(),
        3
    );
    Ok(())
}

/// The compiled workbook whose `S1!A1` counts the sheets after text that holds the name of the function, and reads a
/// sheet whose name has a quote.
fn compiled_counting_after_text() -> Result<sheetrs_compile::Compiled, Box<dyn std::error::Error>> {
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
    Ok(compile(&mut book, None, None)?)
}

/// A call that counts the sheets is found after text that holds the name of the function and a sheet name with a
/// quote, and the sheet after the last one that is read stays.
#[test]
fn counting_call_is_found_by_the_parser() -> TestResult {
    let compiled = compiled_counting_after_text()?;
    assert_eq!(
        sheetrs_compile::workbook_of(&compiled.payload)?
            .sheets()
            .count(),
        4
    );
    Ok(())
}

#[test]
fn counting_call_found_by_the_parser_gives_the_value_it_defines() -> TestResult {
    let mut program = Program::load(&compiled_counting_after_text()?.payload)?;
    assert_eq!(
        scalar(&program.run(&Values::default(), &clock())?, "S1!A1"),
        Some(Scalar::Text("SHEETS()43".to_owned()))
    );
    Ok(())
}

/// `Mid` stays, so that `Out` is still the third sheet.
#[test]
fn a_call_that_gives_the_position_of_a_sheet_keeps_its_place() -> TestResult {
    let mut book = three("In!A1+_xlfn.SHEET(Out!A2)")?;
    let compiled = compile(&mut book, None, None)?;
    let kept = sheetrs_compile::workbook_of(&compiled.payload)?;
    assert_eq!(kept.sheets().count(), 3);
    Ok(())
}

/// `Mid` stays emptied of what nothing reads.
#[test]
fn a_call_that_gives_the_position_of_a_sheet_empties_the_sheet_that_nothing_reads() -> TestResult {
    let mut book = three("In!A1+_xlfn.SHEET(Out!A2)")?;
    let compiled = compile(&mut book, None, None)?;
    let kept = sheetrs_compile::workbook_of(&compiled.payload)?;
    assert!(!holds(&kept, "Mid", "A1"));
    Ok(())
}

#[test]
fn a_call_that_gives_the_position_of_a_sheet_gives_the_place_it_defines() -> TestResult {
    let mut book = three("In!A1+_xlfn.SHEET(Out!A2)")?;
    let compiled = compile(&mut book, None, None)?;
    let mut program = Program::load(&compiled.payload)?;
    assert_eq!(
        scalar(&program.run(&Values::default(), &clock())?, "Out!A1"),
        Some(number(13.0))
    );
    Ok(())
}

/// The workbook of [`model`] compiled with the cell `Calc!D2` of its array formula as the only output.
fn compiled_array_cell() -> Result<sheetrs_compile::Compiled, Box<dyn std::error::Error>> {
    let manifest =
        Manifest::from_json(br#"{"version": 1, "outputs": {"refs": ["Calc!D2"]}, "inputs": {}}"#)?;
    Ok(compile(&mut model()?, Some(&manifest), None)?)
}

#[test]
fn an_array_formula_is_kept_whole() -> TestResult {
    let kept = sheetrs_compile::workbook_of(&compiled_array_cell()?.payload)?;
    let view = kept.sheet("Calc").expect("sheet");
    assert_eq!(view.array_areas().len(), 1);
    Ok(())
}

#[test]
fn an_array_formula_keeps_the_cells_it_covers() -> TestResult {
    let kept = sheetrs_compile::workbook_of(&compiled_array_cell()?.payload)?;
    for cell in ["D1", "D3"] {
        assert!(holds(&kept, "Calc", cell), "{cell}");
    }
    Ok(())
}

#[test]
fn an_array_formula_keeps_what_it_reads() -> TestResult {
    let kept = sheetrs_compile::workbook_of(&compiled_array_cell()?.payload)?;
    assert!(
        kept.sheet("Data")
            .and_then(|v| v.get(at("A3").expect("cell")))
            .is_some()
    );
    Ok(())
}

#[test]
fn an_array_formula_gives_the_value_of_its_cell() -> TestResult {
    let mut program = Program::load(&compiled_array_cell()?.payload)?;
    let outputs = program.run(&Values::default(), &clock())?;
    assert_eq!(scalar(&outputs, "Calc!D2"), Some(number(40.0)));
    Ok(())
}

/// The compiled workbook whose output `S!B1` reads through `INDIRECT`, with a label that nothing reads in `S!C9`.
fn compiled_with_indirect() -> Result<sheetrs_compile::Compiled, Box<dyn std::error::Error>> {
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
    let manifest = Manifest::from_json(br#"{"version": 1, "outputs": {"refs": ["S!B1"]}}"#)?;
    Ok(compile(&mut book, Some(&manifest), None)?)
}

#[test]
fn a_formula_that_calls_indirect_stops_the_pruning() -> TestResult {
    let compiled = compiled_with_indirect()?;
    assert_eq!(compiled.report.counts.kept, compiled.report.counts.cells);
    Ok(())
}

#[test]
fn a_formula_that_calls_indirect_keeps_the_cell_that_nothing_reads() -> TestResult {
    let kept = sheetrs_compile::workbook_of(&compiled_with_indirect()?.payload)?;
    assert!(holds(&kept, "S", "C9"));
    Ok(())
}

#[test]
fn a_formula_that_calls_indirect_warns() -> TestResult {
    assert!(
        compiled_with_indirect()?
            .report
            .warnings
            .iter()
            .any(|w| w.contains("INDIRECT"))
    );
    Ok(())
}

/// The compiled workbook whose output is `S!B1`, which holds `output`, over a sheet `Rates` with a
/// text that nothing names in `C9` and a sheet `Other` whose formula the output does not read.
fn compiled_with_offset(
    output: &str,
    names: &[(&str, &str)],
) -> Result<sheetrs_compile::Compiled, Box<dyn std::error::Error>> {
    let mut book = workbook(
        &[
            ("S", vec![("A1", num(1.0)), ("B1", formula(output))]),
            (
                "Rates",
                vec![
                    ("A1", num(2.0)),
                    ("A2", num(3.0)),
                    ("B5", formula("A2*10")),
                    ("C9", text("kept")),
                ],
            ),
            ("Other", vec![("A1", formula("S!A1+1")), ("A2", num(4.0))]),
        ],
        names,
        &[],
    )?;
    let manifest = Manifest::from_json(br#"{"version": 1, "outputs": {"refs": ["S!B1"]}}"#)?;
    Ok(compile(&mut book, Some(&manifest), None)?)
}

/// Whether the workbook compiled with `output` holds the cell `cell` of `sheet`.
fn offset_keeps(
    output: &str,
    names: &[(&str, &str)],
    sheet: &str,
    cell: &str,
) -> Result<bool, Box<dyn std::error::Error>> {
    let compiled = compiled_with_offset(output, names)?;
    let kept = sheetrs_compile::workbook_of(&compiled.payload)?;
    Ok(holds(&kept, sheet, cell))
}

#[test]
fn offset_keeps_the_whole_sheet_of_its_reference() -> TestResult {
    let output = "SUM(OFFSET(Rates!A1,1,0))";
    assert!(offset_keeps(output, &[], "Rates", "C9")?);
    assert!(offset_keeps(output, &[], "Rates", "B5")?);
    Ok(())
}

#[test]
fn offset_drops_what_is_not_read_in_the_other_sheets() -> TestResult {
    assert!(!offset_keeps(
        "SUM(OFFSET(Rates!A1,1,0))",
        &[],
        "Other",
        "A1"
    )?);
    Ok(())
}

#[test]
fn offset_from_a_name_and_a_name_that_calls_offset_keep_the_sheet_of_the_reference() -> TestResult {
    let names = [
        ("Base", "Rates!$A$1"),
        ("Moved", "OFFSET(Base,1,0)"),
        ("Twice", "Moved*2"),
    ];
    for output in ["SUM(OFFSET(Base,1,0))", "Twice"] {
        assert!(offset_keeps(output, &names, "Rates", "C9")?, "{output}");
        assert!(!offset_keeps(output, &names, "Other", "A1")?, "{output}");
    }
    Ok(())
}

#[test]
fn offset_from_what_is_not_a_reference_keeps_every_cell() -> TestResult {
    let compiled = compiled_with_offset("SUM(OFFSET(IF(S!A1>0,Rates!A1,S!A1),1,0))", &[])?;
    assert_eq!(compiled.report.counts.kept, compiled.report.counts.cells);
    Ok(())
}

#[test]
fn offset_from_an_index_a_range_or_sheets_in_a_run_keeps_their_sheets() -> TestResult {
    for output in [
        "SUM(OFFSET(INDEX(Rates!A1:A2,2),0,0))",
        "SUM(OFFSET(Rates!A1:A2,0,0))",
        "SUM(OFFSET(Rates!A1:INDEX(Rates!A1:A2,2),0,0))",
        "SUM(OFFSET(Rates:Other!A1,1,0))",
    ] {
        assert!(offset_keeps(output, &[], "Rates", "C9")?, "{output}");
    }
    Ok(())
}

#[test]
fn offset_from_a_name_without_a_sheet_keeps_the_sheet_of_the_formula() -> TestResult {
    let output = "SUM(OFFSET(here,0,0))";
    let names = [("here", "$A$1")];
    assert!(!offset_keeps(output, &names, "Rates", "C9")?);
    let mut program = Program::load(&compiled_with_offset(output, &names)?.payload)?;
    let values = program.run(&Values(vec![]), &clock())?;
    assert_eq!(scalar(&values, "S!B1"), Some(number(1.0)));
    Ok(())
}

/// A `LET` shadows the name of the workbook, so the reference of the name does not bound the call.
#[test]
fn offset_from_a_name_that_a_let_binds_keeps_every_cell() -> TestResult {
    let compiled = compiled_with_offset(
        "_xlfn.LET(_xlpm.x,Other!A1,SUM(OFFSET(_xlpm.x,1,0)))",
        &[("x", "Rates!$A$1")],
    )?;
    assert_eq!(compiled.report.counts.kept, compiled.report.counts.cells);
    let mut program = Program::load(&compiled.payload)?;
    let values = program.run(&Values(vec![]), &clock())?;
    assert_eq!(scalar(&values, "S!B1"), Some(number(4.0)));
    Ok(())
}

#[test]
fn a_name_that_reads_itself_or_a_long_chain_of_names_does_not_stop_the_pruning() -> TestResult {
    let chain: Vec<(String, String)> = (0..20)
        .map(|index| (format!("link{index}"), format!("link{}", index + 1)))
        .chain([("link20".to_owned(), "Rates!$A$1".to_owned())])
        .collect();
    let mut names: Vec<(&str, &str)> = chain
        .iter()
        .map(|(name, expression)| (name.as_str(), expression.as_str()))
        .collect();
    names.push(("loop_", "loop_+loop_+loop_"));
    for output in ["SUM(OFFSET(link0,1,0))", "link0+loop_"] {
        assert!(!offset_keeps(output, &names, "Other", "A1")?, "{output}");
    }
    Ok(())
}

#[test]
fn a_compiled_offset_gives_the_cell_it_moves_to() -> TestResult {
    let compiled = compiled_with_offset("OFFSET(Rates!A1,S!A1,1,1,1)+OFFSET(Rates!A1,4,1)", &[])?;
    let mut program = Program::load(&compiled.payload)?;
    let values = program.run(&Values(vec![]), &clock())?;
    assert_eq!(scalar(&values, "S!B1"), Some(number(30.0)));
    Ok(())
}

/// A run of the compiled workbook of [`model`] with `data` as the value of the input `name`.
fn run_model_with(name: &str, data: Data) -> Result<Values, Error> {
    let compiled = compile(&mut model().expect("model"), None, None)?;
    let mut program = Program::load(&compiled.payload)?;
    program.run(&Values(vec![(name.to_owned(), data)]), &clock())
}

#[test]
fn an_input_that_names_no_sheet_is_refused() {
    assert!(matches!(
        run_model_with("Nowhere!A1", Data::Cell(number(1.0))),
        Err(Error::NoSuchSheet(_) | Error::UnknownInput(_))
    ));
}

#[test]
fn an_input_of_the_wrong_shape_is_refused() {
    assert!(matches!(
        run_model_with("Data!A1:A3", Data::Table(vec![vec![number(1.0)]])),
        Err(Error::InputValue { .. })
    ));
}

#[test]
fn an_input_that_is_a_cell_with_a_formula_is_refused() -> TestResult {
    let manifest = Manifest::from_json(br#"{"version": 1, "inputs": {"refs": ["Calc!A1"]}}"#)?;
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

/// The values of a run, of the workbook of `TODAY()`, `RAND()` and `NOW()-TODAY()`, at the serial date `now` with the
/// seed `seed`, as the column of the output.
fn volatile_run(
    program: &mut Program,
    now: f64,
    seed: u64,
) -> Result<Vec<Scalar>, Box<dyn std::error::Error>> {
    let values = program.run(
        &Values::default(),
        &RunOptions {
            now: Some(Now::Serial(now)),
            seed: Some(seed),
            all: false,
        },
    )?;
    Ok(match values.0.first() {
        Some((_, Data::Table(rows))) => rows.iter().map(|row| row[0].clone()).collect(),
        _ => Vec::new(),
    })
}

fn volatile_program() -> Result<Program, Box<dyn std::error::Error>> {
    volatile_program_fixing(|_| {})
}

/// The program of [`volatile_program`] compiled with the manifest that `fix` changes.
fn volatile_program_fixing(
    fix: impl FnOnce(&mut Manifest),
) -> Result<Program, Box<dyn std::error::Error>> {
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
    let mut manifest = detect(&book)?;
    fix(&mut manifest);
    let compiled = compile(&mut book, Some(&manifest), None)?;
    Ok(Program::load(&compiled.payload)?)
}

#[test]
fn today_takes_the_clock_that_is_injected() -> TestResult {
    let cells = volatile_run(&mut volatile_program()?, 45_123.25, 9)?;
    assert_eq!(cells[0], number(45_123.0));
    Ok(())
}

#[test]
fn now_minus_today_gives_the_time_of_the_clock_that_is_injected() -> TestResult {
    let cells = volatile_run(&mut volatile_program()?, 45_123.25, 9)?;
    assert_eq!(cells[2], number(0.25));
    Ok(())
}

#[test]
fn the_same_clock_and_seed_give_the_same_run() -> TestResult {
    let mut program = volatile_program()?;
    let first = volatile_run(&mut program, 45_123.25, 9)?;
    assert_eq!(volatile_run(&mut program, 45_123.25, 9)?, first);
    Ok(())
}

#[test]
fn another_seed_gives_another_rand() -> TestResult {
    let mut program = volatile_program()?;
    let first = volatile_run(&mut program, 45_123.25, 9)?;
    assert_ne!(volatile_run(&mut program, 45_123.25, 10)?[1], first[1]);
    Ok(())
}

/// The options of a run that gives the moment `now` and no seed.
fn only_now(now: f64) -> RunOptions {
    RunOptions {
        now: Some(Now::Serial(now)),
        ..RunOptions::default()
    }
}

#[test]
fn the_seed_of_the_manifest_is_the_seed_of_a_run() -> TestResult {
    let mut fixed = volatile_program_fixing(|manifest| manifest.seed = Some(9))?;
    let mut given = volatile_program()?;
    let outputs = |program: &mut Program,
                   options: &RunOptions|
     -> Result<Scalar, Box<dyn std::error::Error>> {
        match program.run(&Values::default(), options)?.0.first() {
            Some((_, Data::Table(rows))) => Ok(rows[1][0].clone()),
            _ => Err("no output".into()),
        }
    };
    assert_eq!(
        outputs(&mut fixed, &only_now(45_123.25))?,
        volatile_run(&mut given, 45_123.25, 9)?[1]
    );
    Ok(())
}

#[test]
fn the_seed_given_to_a_run_wins_over_the_one_of_the_manifest() -> TestResult {
    let mut fixed = volatile_program_fixing(|manifest| manifest.seed = Some(9))?;
    let mut given = volatile_program()?;
    assert_eq!(
        volatile_run(&mut fixed, 45_123.25, 10)?[1],
        volatile_run(&mut given, 45_123.25, 10)?[1]
    );
    Ok(())
}

#[test]
fn the_all_of_the_manifest_does_not_make_a_run_calculate_every_formula() -> TestResult {
    let mut trusted = formula("1+1");
    trusted.value = Value::Number(99.0);
    trusted.stale = false;
    let mut book = workbook(
        &[("S", vec![("A1", trusted), ("A2", formula("RAND()"))])],
        &[],
        &[],
    )?;
    let mut manifest = detect(&book)?;
    manifest.all = true;
    let compiled = compile(&mut book, Some(&manifest), None)?;
    let mut program = Program::load(&compiled.payload)?;
    program.run(&Values::default(), &only_now(45_123.25))?;
    let report = program.report().expect("report");
    assert!(report.calculated < report.formulas, "{report:?}");
    Ok(())
}

#[test]
fn the_all_of_the_manifest_calculates_the_formulas_the_file_is_trusted_for_when_it_is_compiled()
-> TestResult {
    let cached = |all: bool| -> Result<Scalar, Box<dyn std::error::Error>> {
        let mut cell = formula("1+1");
        cell.value = Value::Number(99.0);
        cell.stale = false;
        let mut book = workbook(&[("S", vec![("A1", cell)])], &[], &[])?;
        let mut manifest = detect(&book)?;
        manifest.all = all;
        let compiled = compile(&mut book, Some(&manifest), None)?;
        let outputs = Program::load(&compiled.payload)?.outputs();
        match outputs.0.first() {
            Some((_, Data::Cell(scalar))) => Ok(scalar.clone()),
            _ => Err("no output".into()),
        }
    };
    assert_eq!(cached(true)?, number(2.0));
    assert_eq!(cached(false)?, number(99.0));
    Ok(())
}

#[test]
fn the_manifest_of_a_compiled_form_states_its_seed_and_not_the_all_of_the_compilation() -> TestResult
{
    let program = volatile_program_fixing(|manifest| {
        manifest.seed = Some(9);
        manifest.all = true;
    })?;
    let text = program.manifest().to_json()?;
    assert!(
        text.contains(r#""seed": 9"#) && !text.contains("all"),
        "{text}"
    );
    Ok(())
}

#[test]
fn the_manifest_of_a_compiled_form_states_no_seed_unless_it_is_fixed() -> TestResult {
    let text = volatile_program()?.manifest().to_json()?;
    assert!(!text.contains("seed") && !text.contains("all"), "{text}");
    Ok(())
}

/// The outputs of a run of the compiled workbook of [`model`] with the inputs that a JSON text gives.
fn run_model_with_json() -> Result<Values, Box<dyn std::error::Error>> {
    let compiled = compile(&mut model()?, None, None)?;
    let mut program = Program::load(&compiled.payload)?;
    let inputs = Values::from_json(br#"{"inputs": {"Data!B1": 2, "Data!A1:A3": [1, 2, 4]}}"#)?;
    Ok(program.run(&inputs, &clock())?)
}

#[test]
fn inputs_in_json_set_the_values_of_a_run() -> TestResult {
    assert_eq!(
        table(&run_model_with_json()?, "Calc!A1:A3"),
        Some(vec![
            vec![number(7.0)],
            vec![number(14.0)],
            vec![Scalar::Text("low".to_owned())],
        ])
    );
    Ok(())
}

#[test]
fn inputs_in_json_leave_the_error_of_a_formula_as_it_is() -> TestResult {
    assert_eq!(
        scalar(&run_model_with_json()?, "Calc!B1"),
        Some(Scalar::Error("#DIV/0!".to_owned()))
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

/// The workbook that the program of the embedded file of [`model`] writes with the inputs `Data!B1` of 2 and
/// `Data!A1:A3` of 1, 2 and 4, and the program.
fn embedded_whole() -> Result<(Workbook, Program, Values), Box<dyn std::error::Error>> {
    use sheetrs_compile::{Book, BookFormat, read_book};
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
    Ok((whole, Program::load(&compiled.payload)?, inputs))
}

#[test]
fn an_embedded_book_is_written_with_the_inputs_given() -> TestResult {
    use sheetrs_compile::{BookFormat, write_book};
    let (whole, _, _) = embedded_whole()?;
    let directory = paths::unique_path("embedded_out", "d");
    std::fs::create_dir_all(&directory)?;
    let path = directory.join("embedded_out.xlsx");
    write_book(&whole, BookFormat::Xlsx, &path)?;
    let back = sheetrs_xlsx::read(std::fs::File::open(&path)?)?;
    std::fs::remove_dir_all(&directory)?;
    let calc = back.sheet("Calc").expect("sheet");
    let value = |cell: &str| calc.get(at(cell).expect("cell")).map(|c| c.to_cell().value);
    for (cell, want) in [("A1", 7.0), ("A2", 14.0), ("B3", 14.0)] {
        assert_eq!(value(cell), Some(Value::Number(want)), "{cell}");
    }
    Ok(())
}

/// The same inputs through the compiled form give the same outputs.
#[test]
fn the_inputs_of_an_embedded_book_give_the_same_outputs_through_the_compiled_form() -> TestResult {
    let (_, mut running, inputs) = embedded_whole()?;
    let outputs = running.run(&inputs, &clock())?;
    assert_eq!(scalar(&outputs, "Calc!B3"), Some(number(14.0)));
    Ok(())
}

/// Delimited text holds one sheet: each sheet gets a file, named as the office names them.
#[test]
fn an_embedded_book_written_as_csv_has_a_file_for_each_sheet() -> TestResult {
    use sheetrs_compile::{BookFormat, write_book};
    let (whole, _, _) = embedded_whole()?;
    let directory = paths::unique_path("embedded_out_csv", "d");
    std::fs::create_dir_all(&directory)?;
    let csv = directory.join("embedded_out.csv");
    write_book(&whole, BookFormat::Csv, &csv)?;
    for view in whole.sheets() {
        assert!(
            directory
                .join(format!("embedded_out-{}.csv", view.name()))
                .exists(),
            "{}",
            view.name()
        );
    }
    std::fs::remove_dir_all(&directory)?;
    Ok(())
}

/// The file of a sheet holds the values that the run gave.
#[test]
fn an_embedded_book_written_as_csv_has_the_values_of_the_run_in_the_file_of_its_sheet() -> TestResult
{
    use sheetrs_compile::{BookFormat, write_book};
    let (whole, _, _) = embedded_whole()?;
    let directory = paths::unique_path("embedded_out_csv_values", "d");
    std::fs::create_dir_all(&directory)?;
    let csv = directory.join("embedded_out.csv");
    write_book(&whole, BookFormat::Csv, &csv)?;
    let calc = std::fs::read_to_string(directory.join("embedded_out-Calc.csv"))?;
    std::fs::remove_dir_all(&directory)?;
    assert!(calc.contains("7,"), "{calc}");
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

/// One cell and a stretch of the rectangle `Data!A1:A3` that the detection found.
#[test]
fn a_cell_of_an_input_range_is_an_input() -> TestResult {
    let compiled = compile(&mut model()?, None, None)?;
    let mut program = Program::load(&compiled.payload)?;
    let inputs = Values(vec![("Data!A2".to_owned(), Data::Cell(number(100.0)))]);
    let outputs = program.run(&inputs, &clock())?;
    assert_eq!(
        table(&outputs, "Calc!A1:A3").map(|rows| rows[0][0].clone()),
        Some(number(140.5))
    );
    Ok(())
}

#[test]
fn a_stretch_that_is_not_in_an_input_range_is_refused() {
    assert!(matches!(
        run_model_with("Data!A2:A9", Data::Table(vec![vec![number(1.0)]; 8])),
        Err(Error::UnknownInput(_))
    ));
}

/// The values the inputs have now are the input data of a run that changes nothing.
#[test]
fn the_values_the_inputs_have_are_the_input_data_of_a_run_that_changes_nothing() -> TestResult {
    let compiled = compile(&mut model()?, None, None)?;
    let mut program = Program::load(&compiled.payload)?;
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

/// The number of formulas that a run of the compiled [`volatile_model`] calculates with the inputs `cells`, a list of
/// the cell of an input and its value.
fn calculated_by(cells: &[(&str, f64)]) -> Result<usize, Box<dyn std::error::Error>> {
    let compiled = compile(&mut volatile_model()?, None, None)?;
    let mut program = Program::load(&compiled.payload)?;
    let inputs = Values(
        cells
            .iter()
            .map(|(cell, value)| ((*cell).to_owned(), Data::Cell(number(*value))))
            .collect(),
    );
    calculated(&mut program, &inputs)
}

/// Nothing changes: the volatile formula and what reads it are the only ones that are pending.
#[test]
fn a_run_that_changes_no_input_calculates_the_volatile_formulas_only() -> TestResult {
    assert_eq!(calculated_by(&[])?, 2);
    Ok(())
}

/// The value an input has is not a change.
#[test]
fn an_input_given_the_value_it_has_is_not_a_change() -> TestResult {
    assert_eq!(calculated_by(&[("In!A1", 1.0)])?, 2);
    Ok(())
}

/// A1 feeds Out!A1, which feeds A2 and A7; plus the volatile pair.
#[test]
fn a_changed_input_calculates_the_formulas_it_feeds_through_others() -> TestResult {
    assert_eq!(calculated_by(&[("In!A1", 5.0)])?, 5);
    Ok(())
}

/// A2 feeds Out!A3 and A7.
#[test]
fn a_changed_input_calculates_the_formulas_that_read_it() -> TestResult {
    assert_eq!(calculated_by(&[("In!A2", 9.0)])?, 4);
    Ok(())
}

/// A3 feeds Out!A5, which is volatile already, and A6.
#[test]
fn a_changed_input_does_not_calculate_a_volatile_formula_twice() -> TestResult {
    assert_eq!(calculated_by(&[("In!A3", 4.0)])?, 3);
    Ok(())
}

/// Two inputs together calculate the union of what they feed.
#[test]
fn two_changed_inputs_calculate_the_union_of_what_they_feed() -> TestResult {
    assert_eq!(calculated_by(&[("In!A1", 6.0), ("In!A3", 7.0)])?, 6);
    Ok(())
}

/// The program compiled from `book` after the workbook is calculated and written as the XLSX file that the
/// artifact carries.
fn embedded_program(mut book: Workbook) -> Result<Program, Box<dyn std::error::Error>> {
    use sheetrs_compile::{Book, BookFormat, read_book};
    recalculate(
        &mut book,
        Options {
            now: Clock::Fixed(45_000.5),
            all: true,
        },
    )?;
    let file = Book {
        format: BookFormat::Xlsx,
        sheet: String::new(),
        bytes: xlsx_of(&book)?,
    };
    let compiled = compile(&mut read_book(&file)?, None, Some(file))?;
    Ok(Program::load(&compiled.payload)?)
}

/// The cells of the column `Out!A1:A7` of [`volatile_model`] that a run gives.
fn out_column(values: &Values) -> Result<Vec<Scalar>, Box<dyn std::error::Error>> {
    let rows = table(values, "Out!A1:A7").ok_or("no Out!A1:A7")?;
    Ok(rows.into_iter().map(|row| row[0].clone()).collect())
}

/// What the formulas of [`volatile_model`] define for the inputs `In!A1:A3`, with the random cell `Out!A4` read
/// from the run: `RAND()` is in [0, 1) and `Out!A5` is that number times the third input.
fn assert_out_is_defined(column: &[Scalar], inputs: [f64; 3], sum: f64, scenario: &str) {
    let [first, second, third] = inputs;
    let defined = [
        (0, first * 10.0),
        (1, first * 10.0 + 1.0),
        (2, second * 10.0),
        (5, third),
        (6, sum),
    ];
    for (at, expected) in defined {
        assert_eq!(column[at], number(expected), "{scenario}: Out!A{}", at + 1);
    }
    let Scalar::Number(random) = column[3] else {
        panic!("{scenario}: Out!A4 is {:?}", column[3]);
    };
    assert!((0.0..1.0).contains(&random), "{scenario}: {random}");
    assert_eq!(column[4], number(random * third), "{scenario}: Out!A5");
}

/// Each set of inputs gives the values that the formulas define, and an input that a set leaves out has
/// the value of the workbook.
const VOLATILE_SCENARIOS: [(&str, [f64; 3], f64); 3] = [
    (r"{}", [1.0, 2.0, 3.0], 41.0),
    (r#"{"In!A1": 5}"#, [5.0, 2.0, 3.0], 121.0),
    (
        r#"{"In!A1": -2.5, "In!A2": 0, "In!A3": 1e300}"#,
        [-2.5, 0.0, 1e300],
        -49.0,
    ),
];

#[test]
fn a_compiled_run_gives_the_values_the_formulas_define_for_each_set_of_inputs() -> TestResult {
    let mut program = embedded_program(volatile_model()?)?;
    for (scenario, inputs, sum) in VOLATILE_SCENARIOS {
        let run = program.run(&Values::from_json(scenario.as_bytes())?, &clock())?;
        assert_out_is_defined(&out_column(&run)?, inputs, sum, scenario);
    }
    Ok(())
}

#[test]
fn a_compiled_run_that_calculates_everything_gives_the_values_the_formulas_define() -> TestResult {
    let mut program = embedded_program(volatile_model()?)?;
    for (scenario, inputs, sum) in VOLATILE_SCENARIOS {
        let run = program.run(&Values::from_json(scenario.as_bytes())?, &clock_all())?;
        assert_out_is_defined(&out_column(&run)?, inputs, sum, scenario);
        let report = program.report().ok_or("no report")?;
        assert_eq!(report.calculated, report.formulas, "{scenario}");
    }
    Ok(())
}

/// The program of a workbook with iteration on, where `B1 = C1*0.5 + A1` and `C1 = B1*0.25`.
fn iterating_program() -> Result<Program, Box<dyn std::error::Error>> {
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
    embedded_program(original)
}

/// Whether a run of `program` with the input `scenario` gives, for `A1` of `first`, the fixed point of the loop.
fn assert_fixed_point(
    program: &mut Program,
    scenario: &str,
    first: f64,
) -> Result<(), Box<dyn std::error::Error>> {
    let run = program.run(&Values::from_json(scenario.as_bytes())?, &clock())?;
    let rows = table(&run, "S!B1:D1").ok_or("no S!B1:D1")?;
    let fixed_point = first / 0.875;
    for (found, expected) in
        rows[0]
            .iter()
            .zip([fixed_point, fixed_point * 0.25, fixed_point + 1.0])
    {
        assert!(
            matches!(found, Scalar::Number(value) if (value - expected).abs() < 1e-3),
            "{scenario}: {found:?} is not {expected}"
        );
    }
    Ok(())
}

/// With iteration on, `B1 = C1*0.5 + A1` and `C1 = B1*0.25` converge to `B1 = A1/0.875`, which is where the
/// loop stops to within the minimum change of 0.001.
#[test]
fn a_compiled_run_with_iteration_gives_the_fixed_point_of_the_loop() -> TestResult {
    assert_fixed_point(&mut iterating_program()?, r"{}", 10.0)?;
    Ok(())
}

#[test]
fn a_compiled_run_with_iteration_gives_the_fixed_point_of_a_changed_input() -> TestResult {
    assert_fixed_point(&mut iterating_program()?, r#"{"S!A1": 20}"#, 20.0)?;
    Ok(())
}

/// A second run with the same input starts from what the first left.
#[test]
fn a_second_run_with_iteration_and_the_same_input_gives_the_same_fixed_point() -> TestResult {
    let mut program = iterating_program()?;
    assert_fixed_point(&mut program, r#"{"S!A1": 20}"#, 20.0)?;
    assert_fixed_point(&mut program, r#"{"S!A1": 20}"#, 20.0)?;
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

/// The manifest of the workbooks of the macro tests: the input `In!A1` and the output `Out!A1`.
fn macro_manifest() -> Result<Manifest, Box<dyn std::error::Error>> {
    Ok(Manifest::from_json(
        br#"{"version": 1,"inputs": {"refs": ["In!A1"]},"outputs": {"refs": ["Out!A1"]}}"#,
    )?)
}

/// The compilation of a workbook with macro code whose cell `Out!A1`, which the outputs read, calls a macro.
fn compiled_with_a_macro_in_use() -> Result<sheetrs_compile::Compiled, Box<dyn std::error::Error>> {
    Ok(compile(
        &mut with_macros(three("MYMACRO(In!A1)")?),
        Some(&macro_manifest()?),
        None,
    )?)
}

/// The compilation of a workbook with macro code whose macro is called by a cell that the pruning removes.
fn compiled_with_a_macro_pruned() -> Result<sheetrs_compile::Compiled, Box<dyn std::error::Error>> {
    let mut book = with_macros(workbook(
        &[
            ("In", vec![("A1", num(10.0))]),
            ("Mid", vec![("A1", formula("MYMACRO(1)"))]),
            ("Out", vec![("A1", formula("In!A1*2"))]),
        ],
        &[],
        &[],
    )?);
    Ok(compile(&mut book, Some(&macro_manifest()?), None)?)
}

/// A call to a macro in a cell that the outputs read: the warning is given when it is compiled.
#[test]
fn the_macro_warning_is_given_when_a_cell_that_stays_calls_a_macro() -> TestResult {
    assert_eq!(
        compiled_with_a_macro_in_use()?.report.security_warning,
        Some(sheetrs_core::MACRO_WARNING)
    );
    Ok(())
}

#[test]
fn the_macro_modules_travel_with_the_compiled_form() -> TestResult {
    assert_eq!(
        sheetrs_compile::workbook_of(&compiled_with_a_macro_in_use()?.payload)?
            .macro_modules()
            .len(),
        1
    );
    Ok(())
}

#[test]
fn the_macro_warning_is_given_when_the_artifact_is_loaded() -> TestResult {
    let program = sheetrs_compile::load(&compiled_with_a_macro_in_use()?.payload.to_bytes()?)?;
    assert_eq!(
        program.security_warning(),
        Some(sheetrs_core::MACRO_WARNING)
    );
    Ok(())
}

/// The macro is called by a cell that the pruning removes: no cell that stays uses it.
#[test]
fn no_macro_warning_is_given_when_the_cell_that_calls_it_is_pruned() -> TestResult {
    let pruned = compiled_with_a_macro_pruned()?;
    assert_eq!(pruned.report.security_warning, None);
    Ok(())
}

#[test]
fn no_macro_warning_is_given_when_the_artifact_of_a_pruned_call_is_loaded() -> TestResult {
    let pruned = compiled_with_a_macro_pruned()?;
    let program = sheetrs_compile::load(&pruned.payload.to_bytes()?)?;
    assert_eq!(program.security_warning(), None);
    Ok(())
}

#[test]
fn pruning_the_cell_that_calls_a_macro_keeps_the_declared_output() -> TestResult {
    let pruned = compiled_with_a_macro_pruned()?;
    let program = sheetrs_compile::load(&pruned.payload.to_bytes()?)?;
    assert_eq!(program.manifest().outputs.places()?.len(), 1);
    Ok(())
}

/// Without macro code a call to a name that does not exist is not a macro.
#[test]
fn a_call_to_an_unknown_name_without_macro_code_is_no_macro() -> TestResult {
    let plain = compile(
        &mut three("MYMACRO(In!A1)")?,
        Some(&macro_manifest()?),
        None,
    )?;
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
fn embedded_book_with_a_percent_format() -> Result<Workbook, Box<dyn std::error::Error>> {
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
    Ok(program.run_book(&inputs, &clock())?)
}

#[test]
fn embedded_book_keeps_number_formats() -> TestResult {
    let whole = embedded_book_with_a_percent_format()?;
    assert_eq!(whole.number_format_of(0, at("A1")?), "0.00%");
    Ok(())
}

/// The formulas of the book written are calculated with the values of the inputs put in.
#[test]
fn embedded_book_with_number_formats_has_the_inputs_put_in_calculated() -> TestResult {
    let whole = embedded_book_with_a_percent_format()?;
    let view = whole.sheet("S").expect("sheet");
    assert_eq!(
        view.get(at("B1")?).map(|cell| cell.to_cell().value),
        Some(Value::Number(1.0))
    );
    Ok(())
}

/// The compilation of the workbook whose formulas `S!B1` and `S!C1` the parser does not read, with a constant in `S!D5`
/// and a sheet `T` that nothing reads.
fn compiled_unreadable() -> Result<sheetrs_compile::Compiled, Box<dyn std::error::Error>> {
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
        br#"{"version": 1, "inputs": {"refs": ["S!A1"]}, "outputs": {"refs": ["S!B1:C1"]}}"#,
    )?;
    Ok(compile(&mut original, Some(&manifest), None)?)
}

/// The compiler warns that cells holding an error value stay.
#[test]
fn unreadable_formula_is_an_error_value_that_is_warned() -> TestResult {
    let compiled = compiled_unreadable()?;
    let warnings = &compiled.report.warnings;
    assert!(
        warnings
            .iter()
            .any(|warning| warning.starts_with("2 cells that stay hold an error value")),
        "{warnings:?}"
    );
    Ok(())
}

/// A formula that the parser does not read calls nothing: the compilation prunes as usual.
#[test]
fn an_unreadable_formula_does_not_stop_the_pruning() -> TestResult {
    let compiled = compiled_unreadable()?;
    let warnings = &compiled.report.warnings;
    assert!(
        !warnings
            .iter()
            .any(|warning| warning.contains("every cell is kept")),
        "{warnings:?}"
    );
    Ok(())
}

#[test]
fn an_unreadable_formula_leaves_the_sheet_that_nothing_reads_dropped() -> TestResult {
    let kept = sheetrs_compile::workbook_of(&compiled_unreadable()?.payload)?;
    assert!(kept.sheet("T").is_none());
    Ok(())
}

#[test]
fn an_unreadable_formula_leaves_the_cell_that_nothing_reads_dropped() -> TestResult {
    let kept = sheetrs_compile::workbook_of(&compiled_unreadable()?.payload)?;
    assert!(!holds(&kept, "S", "D5"));
    Ok(())
}

/// An unreadable formula is an error value like any other.
#[test]
fn an_unreadable_formula_gives_its_error_value() -> TestResult {
    let mut program = Program::load(&compiled_unreadable()?.payload)?;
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

/// The manifest of the workbook of [`shown_book`]: the inputs `S!A1:A2` and the outputs `S!B1:B2` and `S!C1:C2`.
fn shown_manifest() -> Result<Manifest, Box<dyn std::error::Error>> {
    Ok(Manifest::from_json(
        br#"{"version": 1, "inputs": {"refs": ["S!A1:A2"]},
             "outputs": {"refs": ["S!B1:B2", "S!C1:C2"]}}"#,
    )?)
}

/// The inputs of [`shown_book`] that `A1` and `A2` show as 0.13 and 7.56.
fn shown_inputs() -> Values {
    Values(vec![(
        "S!A1:A2".into(),
        Data::Table(vec![
            vec![Scalar::Number(0.125)],
            vec![Scalar::Number(7.555)],
        ]),
    )])
}

/// The outputs that the workbook of [`shown_book`] gives for [`shown_inputs`], as the flow that opens the book gives them.
fn shown_reference() -> Result<Values, Box<dyn std::error::Error>> {
    let (reference, _) = sheetrs_compile::reference_run(
        shown_manifest()?.to_json()?.as_bytes(),
        shown_book()?,
        &shown_inputs(),
        &clock(),
    )?;
    Ok(reference)
}

fn shown_program() -> Result<Program, Box<dyn std::error::Error>> {
    let compiled = compile(&mut shown_book()?, Some(&shown_manifest()?), None)?;
    Ok(Program::load(&compiled.payload)?)
}

#[test]
fn compiled_form_keeps_the_number_formats_of_a_workbook_with_precision_as_shown() -> TestResult {
    let compiled = compile(&mut shown_book()?, Some(&shown_manifest()?), None)?;
    let decoded = decode(&compiled.payload.model)?;
    for pos in ["A1", "A2", "B1", "C1"] {
        assert_eq!(
            decoded.number_format_of(0, at(pos)?),
            shown_book()?.number_format_of(0, at(pos)?),
            "{pos}"
        );
    }
    Ok(())
}

#[test]
fn compiled_form_calculates_with_precision_as_shown_as_the_workbook_does() -> TestResult {
    assert_eq!(
        shown_program()?.run(&shown_inputs(), &clock())?,
        shown_reference()?
    );
    Ok(())
}

#[test]
fn compiled_form_calculating_everything_with_precision_as_shown_gives_what_the_workbook_does()
-> TestResult {
    assert_eq!(
        shown_program()?.run(&shown_inputs(), &clock_all())?,
        shown_reference()?
    );
    Ok(())
}

/// The inputs are 0.125 and 7.555, which `A1` and `A2` show as 0.13 and 7.56 (precision as shown): `B1` is 13 + 756.
#[test]
fn precision_as_shown_rounds_the_inputs_that_a_formula_reads() -> TestResult {
    let first = table(&shown_reference()?, "S!B1:B2").ok_or("the outputs of B")?;
    assert_eq!(first[0], vec![Scalar::Number(769.0)]);
    Ok(())
}

/// The array cell `C1` is 13: the inputs that an array formula reads are rounded as shown too.
#[test]
fn precision_as_shown_rounds_the_inputs_that_an_array_formula_reads() -> TestResult {
    let second = table(&shown_reference()?, "S!C1:C2").ok_or("the outputs of C")?;
    assert_eq!(second[0], vec![Scalar::Number(13.0)]);
    Ok(())
}

/// The compilation of a workbook of the grammar of ODS where `S!D2` reads the name `Sales`, which stands for the cell
/// under the label `Sales` in `S!A1`, with a farther label of the same text in `S!H1`.
fn compiled_with_a_label_name() -> Result<sheetrs_compile::Compiled, Box<dyn std::error::Error>> {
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
        br#"{"version": 1, "inputs": {"refs": ["S!A2"]}, "outputs": {"refs": ["S!D2"]}}"#,
    )?;
    Ok(compile(&mut book, Some(&manifest), None)?)
}

#[test]
fn pruning_keeps_the_label_that_a_name_stands_for() -> TestResult {
    let kept = decode(&compiled_with_a_label_name()?.payload.model)?;
    for address in ["A1", "A2", "A3", "H1"] {
        let pos = at(address)?;
        let held = kept.sheet("S").and_then(|view| view.get(pos));
        assert!(held.is_some(), "{address}");
    }
    Ok(())
}

#[test]
fn a_run_with_a_name_that_stands_for_a_label_gives_the_value_it_defines() -> TestResult {
    let mut program = Program::load(&compiled_with_a_label_name()?.payload)?;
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

/// The manifest of the workbook of [`spill_book`]: the inputs `S!B1:B3` and the outputs `S!D1:D3`.
fn spill_manifest() -> Result<Manifest, Box<dyn std::error::Error>> {
    Ok(Manifest::from_json(
        br#"{"version": 1, "inputs": {"refs": ["S!B1:B3"]}, "outputs": {"refs": ["S!D1:D3"]}}"#,
    )?)
}

/// The inputs `S!B1:B3` of 1, 10 and 7.
fn spill_inputs() -> Values {
    Values(vec![(
        "S!B1:B3".into(),
        Data::Table(vec![
            vec![Scalar::Number(1.0)],
            vec![Scalar::Number(10.0)],
            vec![Scalar::Number(7.0)],
        ]),
    )])
}

/// The outputs that the workbook of [`spill_book`] gives for [`spill_inputs`], as the flow that opens the book gives
/// them.
fn spill_reference() -> Result<Values, Box<dyn std::error::Error>> {
    let (reference, _) = sheetrs_compile::reference_run(
        spill_manifest()?.to_json()?.as_bytes(),
        spill_book()?,
        &spill_inputs(),
        &clock(),
    )?;
    Ok(reference)
}

#[test]
fn compiled_run_calculates_a_dynamic_array_whole_as_the_workbook_with_the_inputs_does() -> TestResult
{
    let compiled = compile(&mut spill_book()?, Some(&spill_manifest()?), None)?;
    let mut program = Program::load(&compiled.payload)?;
    assert_eq!(program.run(&spill_inputs(), &clock())?, spill_reference()?);
    Ok(())
}

/// The array of the workbook with the inputs 1, 10 and 7 doubles them, whatever the result that the file cached.
#[test]
fn a_dynamic_array_with_the_inputs_gives_the_double_of_them() -> TestResult {
    let Some(Data::Table(rows)) = spill_reference()?.0.first().map(|(_, data)| data.clone()) else {
        return Err("the outputs are a table".into());
    };
    assert_eq!(rows[1], vec![Scalar::Number(20.0)]);
    Ok(())
}

/// The workbook whose array `S!A1` spills `SEQUENCE(D1)` for the size `size` in `S!D1`.
fn sized_spill(size: f64) -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut book = Workbook::new();
    let mut sheet = book.sheet_builder("S");
    sheet.set(at("D1")?, &num(size))?;
    sheet.fill_array(at("A1")?, at("A1")?, "_xlfn.SEQUENCE(D1)")?;
    sheet.mark_dynamic_array(at("A1")?);
    sheet.finish();
    let spill = Value::Error(sheetrs_core::ErrorKind::Other("#SPILL!".into()));
    book.set_result(0, at("A1")?, &spill)?;
    Ok(book)
}

/// A workbook compiled for the size 3 spills, with the input `size`, as many cells as the input says, and the rest of
/// the output is empty, as the workbook with the input does.
fn assert_spill_of_size(size: f64) -> TestResult {
    let manifest = Manifest::from_json(
        br#"{"version": 1, "inputs": {"refs": ["S!D1"]}, "outputs": {"refs": ["S!A1:A5"]}}"#,
    )?;
    let compiled = compile(&mut sized_spill(3.0)?, Some(&manifest), None)?;
    let inputs = Values(vec![("S!D1".into(), Data::Cell(Scalar::Number(size)))]);
    let (reference, _) = sheetrs_compile::reference_run(
        manifest.to_json()?.as_bytes(),
        sized_spill(3.0)?,
        &inputs,
        &clock(),
    )?;
    let mut program = Program::load(&compiled.payload)?;
    let outputs = program.run(&inputs, &clock())?;
    assert_eq!(outputs, reference, "{size}");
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
    Ok(())
}

#[test]
fn compiled_run_spills_a_larger_dynamic_array_as_the_workbook_with_the_inputs_does() -> TestResult {
    assert_spill_of_size(5.0)
}

#[test]
fn compiled_run_spills_a_smaller_dynamic_array_as_the_workbook_with_the_inputs_does() -> TestResult
{
    assert_spill_of_size(2.0)
}

/// The length that a workbook whose cell line breaks are `breaks` gives, once compiled, for the text `x` and `y`
/// apart by a line break.
fn length_with(
    breaks: sheetrs_core::CellLineBreaks,
) -> Result<Option<Scalar>, Box<dyn std::error::Error>> {
    let manifest = Manifest::from_json(
        br#"{"version": 1, "inputs": {"refs": ["S!A1"]}, "outputs": {"refs": ["S!B1"]}}"#,
    )?;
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
}

#[test]
fn compiled_run_keeps_the_line_breaks_of_the_text_as_the_workbook_it_was_compiled_from()
-> TestResult {
    assert_eq!(
        length_with(sheetrs_core::CellLineBreaks::Kept)?,
        Some(Scalar::Number(3.0))
    );
    Ok(())
}

#[test]
fn compiled_run_drops_the_line_breaks_of_the_text_as_the_workbook_it_was_compiled_from()
-> TestResult {
    assert_eq!(
        length_with(sheetrs_core::CellLineBreaks::Dropped)?,
        Some(Scalar::Number(2.0))
    );
    Ok(())
}

/// The warnings of the compilation of a workbook whose only formula is `formula_text`, with the moment `now`.
fn warnings_of_compiling(
    formula_text: &str,
    now: Now,
) -> Result<Vec<String>, Box<dyn std::error::Error>> {
    let mut book = workbook(&[("S", vec![("A1", formula(formula_text))])], &[], &[])?;
    let manifest = Manifest::from_json(br#"{"version": 1, "outputs": {"refs": ["S!A1"]}}"#)?;
    Ok(compile_at(&mut book, Some(&manifest), None, Some(now))?
        .report
        .warnings)
}

/// The warnings of the calculation of the compilation are those of the compilation: a platform with no time zone reads
/// the local clock as UTC and says so, when a formula calls `NOW`.
#[test]
fn compilation_carries_the_warnings_of_its_calculation() -> TestResult {
    let local = warnings_of_compiling("NOW()", Now::Local)?;
    let has_zone = !cfg!(target_family = "wasm");
    assert_eq!(
        local.iter().any(|warning| warning.contains("local")),
        !has_zone,
        "{local:?}"
    );
    Ok(())
}

#[test]
fn compilation_gives_no_warning_for_the_local_clock_of_a_formula_that_reads_no_clock() -> TestResult
{
    assert_eq!(warnings_of_compiling("1+1", Now::Local)?.len(), 0);
    Ok(())
}

#[test]
fn compilation_gives_no_warning_for_the_utc_clock() -> TestResult {
    assert_eq!(warnings_of_compiling("NOW()", Now::Utc)?.len(), 0);
    Ok(())
}
