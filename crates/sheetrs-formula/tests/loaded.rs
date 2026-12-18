use std::path::{Path, PathBuf};
use std::process::Command;

use sheetrs_formula::{Grammar, grammar_prefix, keeps_cached_result};

/// The prefixes that the oracle's packages declare for a formula grammar: `of`, `oooc` and
/// `msoxl` by their own namespaces, and `ff` for the namespace of `of`.
const PREFIXES: [(&str, Grammar); 4] = [
    ("of", Grammar::OpenFormula),
    ("oooc", Grammar::Calc),
    ("msoxl", Grammar::Excel),
    ("ff", Grammar::OpenFormula),
];

/// Each line is a `table:formula` text, whether `LibreOffice` kept the number that the cell caches
/// (`1` or `0`) and the error it gives instead, as `crates/sheetrs-testkit/oracle/compile_check.py`
/// writes it.
const OBSERVATIONS: &str = include_str!("../data/loaded_observations.tsv");

/// The functions of the catalog and the arities measured for them.
const CATALOG: &str = include_str!("../data/functions.tsv");
const ARITIES: &str = include_str!("../data/arity.tsv");

fn differences(observations: &str) -> Vec<String> {
    observations
        .lines()
        .filter_map(|line| {
            let mut fields = line.split('\t');
            let (text, kept) = (fields.next()?, fields.next()?);
            (keeps_cached_result(text, &PREFIXES) != (kept == "1")).then(|| line.to_owned())
        })
        .collect()
}

#[test]
fn formula_texts_keep_or_lose_their_cached_result_as_the_office_decides() {
    let found = differences(OBSERVATIONS);
    assert!(found.is_empty(), "\n{}", found.join("\n"));
}

#[test]
fn a_formula_with_a_declared_prefix_keeps_its_cached_result() {
    let of = [("of", Grammar::OpenFormula)];
    assert!(keeps_cached_result("of:=1+1", &of));
}

#[test]
fn a_formula_with_an_undeclared_prefix_is_text_and_loses_its_cached_result() {
    assert!(!keeps_cached_result("of:=1+1", &[]));
    assert!(!keeps_cached_result("foo:=1+1", &[]));
}

#[test]
fn a_text_with_an_undeclared_prefix_that_is_no_formula_keeps_its_cached_result() {
    assert!(keeps_cached_result("foo:1+1", &[]));
}

#[test]
fn the_prefix_of_a_text_is_read_as_the_name_of_a_namespace() {
    assert_eq!(grammar_prefix("of:=1"), Some("of"));
    assert_eq!(grammar_prefix("a.b-c_1:x"), Some("a.b-c_1"));
}

#[test]
fn a_text_that_does_not_begin_with_the_name_of_a_namespace_has_no_prefix() {
    assert_eq!(grammar_prefix("1a:x"), None);
    assert_eq!(grammar_prefix(":x"), None);
    assert_eq!(grammar_prefix("a b:x"), None);
    assert_eq!(grammar_prefix("no colon"), None);
}

#[test]
fn a_closing_bracket_without_an_opening_one_loses_the_cached_result_in_the_calc_and_excel_grammars()
{
    let calc = [("oooc", Grammar::Calc), ("msoxl", Grammar::Excel)];
    assert!(!keeps_cached_result("oooc:=]", &calc));
    assert!(!keeps_cached_result("msoxl:=1+]", &calc));
}

#[test]
fn a_closing_bracket_without_an_opening_one_keeps_the_cached_result_in_the_open_formula_grammar() {
    assert!(keeps_cached_result(
        "of:=]",
        &[("of", Grammar::OpenFormula)]
    ));
}

/// The functions of the catalog with a name in ODS and their arguments, and the arities measured, by name.
type Arities = (
    Vec<(&'static str, usize)>,
    Vec<(&'static str, usize, usize)>,
);

fn catalog_and_arities() -> Arities {
    // The fifth field of the catalog is the name in ODS, `-` for a function that has none.
    let catalog: Vec<(&str, usize)> = CATALOG
        .lines()
        .filter_map(|line| {
            let fields: Vec<&str> = line.split('\t').collect();
            let [_, _, count, _, ods] = fields.as_slice() else {
                return None;
            };
            (*ods != "-").then(|| (*ods, count.parse().expect("a number of arguments")))
        })
        .collect();
    let arities: Vec<(&str, usize, usize)> = ARITIES
        .lines()
        .map(|line| {
            let fields: Vec<&str> = line.split('\t').collect();
            let [name, fewest, most] = fields.as_slice() else {
                panic!("not a name and two counts: {line}");
            };
            (
                *name,
                fewest.parse().expect("a number"),
                most.parse().expect("a number"),
            )
        })
        .collect();
    (catalog, arities)
}

#[test]
fn the_functions_of_the_catalog_are_the_ones_with_a_measured_arity() {
    let (catalog, arities) = catalog_and_arities();
    assert_eq!(
        catalog.iter().map(|(name, _)| *name).collect::<Vec<_>>(),
        arities.iter().map(|(name, _, _)| *name).collect::<Vec<_>>(),
    );
}

#[test]
fn the_arities_of_the_functions_match_the_catalog() {
    let (catalog, arities) = catalog_and_arities();
    for ((name, count), (_, fewest, most)) in catalog.iter().zip(&arities) {
        assert!(
            fewest <= count && count <= most,
            "{name} takes {count} arguments in the catalog, {fewest} to {most} measured"
        );
    }
}

/// The seeds of the random texts, and how many each gives.
const SEEDS: [u32; 4] = [301, 302, 303, 304];
const TEXTS_PER_SEED: usize = 2_500;
/// How many processes of the oracle share the texts: the container of the project has two CPUs and
/// 4 GiB, which two processes of `LibreOffice` use without swapping.
const PROCESSES: usize = 2;
/// The random texts of the seeds of `random_texts_keep_or_lose_their_cached_result_as_the_office_decides` that `keeps_cached_result` gets
/// wrong, as the oracle observed them: the open defect of `docs/specs/io/ods/formulas.md`, forms of
/// text whose rule is not modelled. A text that is calculated as the oracle fails the test until it
/// leaves the list.
const TEXT_FORMS_WITH_THE_CACHED_RESULT_NOT_MODELLED: &str =
    include_str!("../../sheetrs-testkit/data/loaded_unmodelled_text_forms.tsv");

const ORACLE_DIR: &str = concat!(env!("CARGO_MANIFEST_DIR"), "/../sheetrs-testkit/oracle");

/// Runs a script of the oracle with the files of `arguments`. Like every oracle test it runs in the
/// container of the project, where `scripts/run.sh` sets `SHEETRS_ORACLE_RUNNER`.
fn run_script(script: &str, arguments: &[&Path]) {
    assert_eq!(
        std::env::var("SHEETRS_ORACLE_RUNNER").as_deref(),
        Ok("local"),
        "the oracle runs in the container of the project: start this with scripts/run.sh"
    );
    let output = Command::new("python3")
        .arg(format!("{ORACLE_DIR}/{script}"))
        .args(arguments)
        .output()
        .expect("the oracle starts");
    assert!(
        output.status.success(),
        "{script} failed: {}",
        String::from_utf8_lossy(&output.stderr)
    );
}

/// The random texts of `SEEDS`, each with what the oracle gave for it in a document of its own.
fn random_observations(work: &Path) -> Vec<String> {
    let mut texts = Vec::new();
    for seed in SEEDS {
        let path = work.join(format!("corpus{seed}.txt"));
        run_script(
            "formula_corpus.py",
            &[
                Path::new(&seed.to_string()),
                Path::new(&TEXTS_PER_SEED.to_string()),
                &path,
            ],
        );
        texts.extend(
            std::fs::read_to_string(&path)
                .expect("the texts are written")
                .lines()
                .map(str::to_owned),
        );
    }
    let size = texts.len().div_ceil(PROCESSES);
    let parts: Vec<(PathBuf, PathBuf)> = texts
        .chunks(size)
        .enumerate()
        .map(|(number, chunk)| {
            let (input, output) = (
                work.join(format!("part{number}.txt")),
                work.join(format!("part{number}.tsv")),
            );
            std::fs::write(&input, chunk.join("\n") + "\n").expect("the part is written");
            (input, output)
        })
        .collect();
    std::thread::scope(|scope| {
        for (input, output) in &parts {
            scope.spawn(move || run_script("compile_check.py", &[input, output]));
        }
    });
    parts
        .iter()
        .flat_map(|(_, output)| {
            std::fs::read_to_string(output)
                .expect("the observations are written")
                .lines()
                .map(str::to_owned)
                .collect::<Vec<_>>()
        })
        .collect()
}

#[test]
#[ignore = "needs LibreOffice"]
fn random_texts_keep_or_lose_their_cached_result_as_the_office_decides() {
    let work = std::env::temp_dir().join(format!("sheetrs-loaded-{}", std::process::id()));
    std::fs::create_dir_all(&work).expect("the directory is made");
    let observations = random_observations(&work);
    std::fs::remove_dir_all(&work).expect("the directory is removed");
    // A text that is only a prefix leaves the cell empty, which the reader of ODS decides.
    let compared: Vec<String> = observations
        .into_iter()
        .filter(|line| {
            let text = line.split('\t').next().unwrap_or_default();
            grammar_prefix(text).is_none_or(|prefix| text != format!("{prefix}:"))
        })
        .collect();
    let found = differences(&compared.join("\n"));
    let listed: Vec<&str> = TEXT_FORMS_WITH_THE_CACHED_RESULT_NOT_MODELLED
        .lines()
        .collect();
    let new: Vec<&String> = found
        .iter()
        .filter(|line| !listed.contains(&line.as_str()))
        .collect();
    let fixed: Vec<&&str> = listed
        .iter()
        .filter(|line| !found.iter().any(|found| found == **line))
        .collect();
    assert!(
        new.is_empty() && fixed.is_empty(),
        "{} of {} differ.\ndiffer and are not listed:\n{}\nlisted and no longer differ:\n{}",
        found.len(),
        compared.len(),
        new.iter()
            .map(|line| line.as_str())
            .collect::<Vec<_>>()
            .join("\n"),
        fixed
            .iter()
            .map(|line| **line)
            .collect::<Vec<_>>()
            .join("\n"),
    );
}
