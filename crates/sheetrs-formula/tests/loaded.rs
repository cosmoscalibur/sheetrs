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
fn libreoffice_keeps_compiling_texts() {
    let found = differences(OBSERVATIONS);
    assert!(found.is_empty(), "\n{}", found.join("\n"));
}

#[test]
fn undeclared_prefix_stays_text() {
    let of = [("of", Grammar::OpenFormula)];
    assert!(keeps_cached_result("of:=1+1", &of));
    assert!(!keeps_cached_result("of:=1+1", &[]));
    assert!(keeps_cached_result("foo:1+1", &[]));
    assert!(!keeps_cached_result("foo:=1+1", &[]));
}

#[test]
fn prefix_shape_namespace() {
    assert_eq!(grammar_prefix("of:=1"), Some("of"));
    assert_eq!(grammar_prefix("a.b-c_1:x"), Some("a.b-c_1"));
    assert_eq!(grammar_prefix("1a:x"), None);
    assert_eq!(grammar_prefix(":x"), None);
    assert_eq!(grammar_prefix("a b:x"), None);
    assert_eq!(grammar_prefix("no colon"), None);
}

#[test]
fn closing_bracket_errors() {
    let calc = [("oooc", Grammar::Calc), ("msoxl", Grammar::Excel)];
    assert!(!keeps_cached_result("oooc:=]", &calc));
    assert!(!keeps_cached_result("msoxl:=1+]", &calc));
    assert!(keeps_cached_result(
        "of:=]",
        &[("of", Grammar::OpenFormula)]
    ));
}

#[test]
fn arities_match_catalog() {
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
    assert_eq!(
        catalog.iter().map(|(name, _)| *name).collect::<Vec<_>>(),
        arities.iter().map(|(name, _, _)| *name).collect::<Vec<_>>(),
    );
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
/// How many processes of the oracle share the texts.
const PROCESSES: usize = 8;
/// How many of the random texts of the seeds of `random_texts_match_libreoffice` `keeps_cached_result`
/// gets wrong: the open defect of `docs/specs/io/ods/formulas.md`, forms of text whose rule is not
/// modelled. The number only goes down: a change that fixes a text lowers it, one that breaks a text
/// fails the test.
const OPEN_DEFECTS: usize = 18;

const ORACLE_DIR: &str = concat!(env!("CARGO_MANIFEST_DIR"), "/../sheetrs-testkit/oracle");
const IMAGE: &str = include_str!("../../../ci/image");

/// Runs a script of the oracle with the files of `arguments`, in the container of the oracle, or
/// here when the process is already in it.
fn run_script(script: &str, arguments: &[&Path]) {
    let mut command = if std::env::var("SHEETRS_ORACLE_RUNNER").as_deref() == Ok("local") {
        let mut command = Command::new("python3");
        command.arg(format!("{ORACLE_DIR}/{script}"));
        command
    } else {
        let identity = |option: &str| {
            let output = Command::new("id").arg(option).output().expect("id runs");
            String::from_utf8_lossy(&output.stdout).trim().to_owned()
        };
        let image =
            std::env::var("SHEETRS_ORACLE_IMAGE").unwrap_or_else(|_| IMAGE.trim().to_owned());
        let mut command = Command::new("docker");
        command
            .args(["run", "--rm", "--network", "none"])
            .args(["--user", &format!("{}:{}", identity("-u"), identity("-g"))])
            .args(["--env", "HOME=/tmp", "--env", "TMPDIR=/var/tmp"])
            .args(["--volume", &format!("{ORACLE_DIR}:/oracle:ro")]);
        let mut directories: Vec<&Path> = arguments
            .iter()
            .filter(|path| path.is_absolute())
            .filter_map(|path| path.parent())
            .collect();
        directories.sort();
        directories.dedup();
        for directory in directories {
            let directory = directory.display();
            command.args(["--volume", &format!("{directory}:{directory}")]);
        }
        command.args([&image, "python3", &format!("/oracle/{script}")]);
        command
    };
    let output = command.args(arguments).output().expect("the oracle starts");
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
fn random_texts_match_libreoffice() {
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
    assert_eq!(
        found.len(),
        OPEN_DEFECTS,
        "{} of {} differ, the open defects are {OPEN_DEFECTS}; lower OPEN_DEFECTS if the number fell:\n{}",
        found.len(),
        compared.len(),
        found.join("\n")
    );
}
