# Solver

What the Solver of `LibreOffice` 26.8 is in the container of the project, observed through its API
(`com.sun.star.sheet.Solver`) on a problem of two variables: maximize `3*A1+2*A2` with `A1+A2 <= 4` and
`A1 <= 3`. The script is `crates/sheetrs-testkit/oracle/observe_solver.py` (`solver_observations.tsv` in `crates/sheetrs-testkit/data`), and `observe_solver_options.py` for the options (`solver_options_observations.tsv`). The solver is not a function of a
cell: it changes the cells of the variables, and no formula calls it, so the engine has no solver and a document
that asks for one (the `solver` settings of a spreadsheet file) is not run by it.

| Behaviour | Observation |
| --- | --- |
| The office lists five implementations, in this order: `DEPSSolverImpl` and `SCOSolverImpl` (nonlinear), `CoinMPSolver` and `LpsolveSolver` (linear and integer) and `SwarmSolver`. | `solver_observations.tsv` |
| `DEPSSolverImpl` and `SCOSolverImpl` need Java and cannot be created in the container (`Could not create Java implementation loader`). | `solver_observations.tsv` |
| `CoinMPSolver` and `LpsolveSolver` offer the properties `EpsilonLevel`, `GenSensitivityReport`, `Integer`, `LimitBBDepth`, `NonNegative`, `SensitivityReport` and `Timeout`, and answer the problem with the value 11 at `A1 = 3`, `A2 = 1`. | `solver_observations.tsv` |
| `SwarmSolver` offers `Algorithm`, `Integer`, `NonNegative` and `Timeout`, and finds the same solution to within `1E-13`, with a result value that is not the value of the objective after the solution. | `solver_observations.tsv` |
| The values of the options of the two linear solvers are `EpsilonLevel` 0, `GenSensitivityReport` false, `LimitBBDepth` true, `Timeout` 100 (seconds) and `Integer` and `NonNegative` true by default; `SwarmSolver` has `Algorithm` 0 and a `Timeout` of 60000 (milliseconds). | `solver_options_observations.tsv` in `sheetrs-calc` |
| On `maximize 3*A1+2*A2` with `2*A1+A2 <= 4.5`, `CoinMPSolver` and `LpsolveSolver` agree with `NonNegative` (9 at `A1 = 0`, `A2 = 4.5`) and with `Integer` and `NonNegative` (8 at 0 and 4). Without `NonNegative` the problem is unbounded: `LpsolveSolver` says it did not succeed, and `CoinMPSolver` says it did, with 6.75 at 2.25 and 0 (and `-1.79769E308` as the value with `Integer`). `LpsolveSolver` with `Integer` and without `NonNegative` says it did not succeed where the same problem without `Integer` is solved with `NonNegative`. | `solver_options_observations.tsv` |
| Solving through the API leaves the cells of the variables at 0 (they held 0.5) whatever the solution is, so it does not write the solution into them, and the document defines no name afterwards, so what the interface saves in a file (the names `solver_*` of the dialog) is not written by the API. `SwarmSolver` draws random starting points: its solution on an unbounded problem is a different number at each run, so it has no answer to replicate there. | `solver_options_observations.tsv` |

## Open defects

| Defect | Stage | Evidence and depends on |
| --- | --- | --- |
| The engine does not run a solver. | formula engine (0.5.0) | The solver is not a function of a cell: it asks a solver of the office for the values of the variables, so the replica would be a linear-programming routine with the options above and not a change of the evaluator. The observation above, for both linear engines and the options they offer, is what it is checked against; whether to build it is the maintainer's decision, and the stage is the formula engine because the values it gives are what formulas read. |
