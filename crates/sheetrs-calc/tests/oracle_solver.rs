//! The solvers of the oracle, observed on a linear problem: which implementations it lists, which
//! of them can be created and what the ones that can give.

use std::process::Command;

const SCRIPT: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/oracle/observe_solver.py"
);

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn solvers_observed() -> Result<(), Box<dyn std::error::Error>> {
    let output = Command::new("python3").arg(SCRIPT).output()?;
    assert!(
        output.status.success(),
        "{}",
        String::from_utf8_lossy(&output.stderr)
    );
    let text = String::from_utf8(output.stdout)?;
    let lines: Vec<Vec<&str>> = text
        .lines()
        .map(|line| line.split('\t').collect())
        .collect();
    let names: Vec<&str> = lines.iter().map(|line| line[0]).collect();
    assert_eq!(
        names,
        [
            "com.sun.star.comp.Calc.NLPSolver.DEPSSolverImpl",
            "com.sun.star.comp.Calc.NLPSolver.SCOSolverImpl",
            "com.sun.star.comp.Calc.CoinMPSolver",
            "com.sun.star.comp.Calc.LpsolveSolver",
            "com.sun.star.comp.Calc.SwarmSolver",
        ]
    );
    for line in &lines[..2] {
        assert!(line[1].starts_with("unavailable:"), "{line:?}");
    }
    for line in &lines[2..4] {
        assert_eq!(
            line[1],
            "EpsilonLevel,GenSensitivityReport,Integer,LimitBBDepth,NonNegative,SensitivityReport,Timeout"
        );
        assert_eq!(&line[2..4], ["True", "11"]);
        assert!(line[4].starts_with("3,1"), "{line:?}");
    }
    assert_eq!(lines[4][1], "Algorithm,Integer,NonNegative,Timeout");
    assert_eq!(lines[4][2], "True");
    Ok(())
}

const OPTIONS_SCRIPT: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/oracle/observe_solver_options.py"
);

/// The linear solvers with the options `Integer` and `NonNegative` on `2*A1+A2 <= 4.5`: what they
/// give, that the cells of the variables are left at 0 whatever the solution is, and that nothing is
/// written into the document.
#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn solver_options_observed() -> Result<(), Box<dyn std::error::Error>> {
    let output = Command::new("python3").arg(OPTIONS_SCRIPT).output()?;
    assert!(
        output.status.success(),
        "{}",
        String::from_utf8_lossy(&output.stderr)
    );
    let text = String::from_utf8(output.stdout)?;
    let lines: Vec<Vec<&str>> = text
        .lines()
        .map(|line| line.split('\t').collect())
        .collect();
    let find = |solver: &str, options: &str| -> Vec<String> {
        lines
            .iter()
            .find(|line| line[0].ends_with(solver) && line.get(1) == Some(&options))
            .map(|line| line[2..].iter().map(|field| (*field).to_owned()).collect())
            .unwrap_or_default()
    };
    // The same answers from both when the variables are not negative, a whole number or not.
    for solver in ["CoinMPSolver", "LpsolveSolver"] {
        assert_eq!(
            find(solver, "Integer=False,NonNegative=True"),
            ["True", "9", "0,4.5", "0,0"]
        );
        assert_eq!(
            find(solver, "Integer=True,NonNegative=True"),
            ["True", "8", "0,4", "0,0"]
        );
    }
    // Free variables make the problem unbounded: the one solver says so, the other gives a point.
    assert_eq!(
        find("LpsolveSolver", "Integer=False,NonNegative=False")[0],
        "False"
    );
    assert_eq!(
        find("CoinMPSolver", "Integer=False,NonNegative=False"),
        ["True", "6.75", "2.25,0", "0,0"]
    );
    assert_eq!(lines.last(), Some(&vec!["names", ""]));
    Ok(())
}
