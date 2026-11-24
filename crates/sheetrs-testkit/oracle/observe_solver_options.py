#!/usr/bin/env python3
"""Observes what the linear solvers of `LibreOffice` give with the options `Integer` and `NonNegative`,
what they leave in the cells of the variables, and what the document holds of them afterwards.

`observe_solver_options.py` maximizes `3*A1+2*A2` with `2*A1+A2 <= 4.5` and prints, for each of
`CoinMPSolver` and `LpsolveSolver` and each combination of the two options, `solver<TAB>options<TAB>
success<TAB>result<TAB>solution<TAB>cells`, where `cells` are the values of `A1` and `A2` after the
solution (they start at 0.5), and at the end `names<TAB>` the names that the document defines.
"""

import importlib.util
import tempfile
import uuid
from pathlib import Path

spec = importlib.util.spec_from_file_location("oracle", Path(__file__).with_name("oracle.py"))
oracle = importlib.util.module_from_spec(spec)
spec.loader.exec_module(oracle)

from com.sun.star.sheet import SolverConstraint
from com.sun.star.sheet.SolverConstraintOperator import LESS_EQUAL
from com.sun.star.table import CellAddress

WORK = Path(oracle.os.environ.get("SHEETRS_WORK", "/home/cosmoscalibur/.cache/sheetrs-work"))
SOLVERS = ["com.sun.star.comp.Calc.CoinMPSolver", "com.sun.star.comp.Calc.LpsolveSolver"]


def address(column, row):
    found = CellAddress()
    found.Sheet, found.Column, found.Row = 0, column, row
    return found


def main():
    work = Path(tempfile.mkdtemp(prefix="solver_options_", dir=WORK))
    pipe = "p" + uuid.uuid4().hex[:8]
    office = oracle.start_office(work, pipe)
    try:
        context = oracle.connect(office, pipe, work / "soffice.log")
        desktop = context.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", context)
        document = oracle.new_document(desktop)
        sheet = document.Sheets.getByIndex(0)
        sheet.getCellRangeByName("B1").setFormula("=3*A1+2*A2")
        sheet.getCellRangeByName("B2").setFormula("=2*A1+A2")
        for name in SOLVERS:
            solver = context.ServiceManager.createInstance(name)
            solver.Document = document
            solver.Objective = address(1, 0)
            solver.Variables = (address(0, 0), address(0, 1))
            constraint = SolverConstraint()
            constraint.Left, constraint.Operator, constraint.Right = address(1, 1), LESS_EQUAL, 4.5
            solver.Constraints = (constraint,)
            solver.Maximize = True
            for integer in (False, True):
                for non_negative in (False, True):
                    solver.setPropertyValue("Integer", integer)
                    solver.setPropertyValue("NonNegative", non_negative)
                    sheet.getCellRangeByName("A1").setValue(0.5)
                    sheet.getCellRangeByName("A2").setValue(0.5)
                    solver.solve()
                    solution = ",".join(f"{value:.6g}" for value in solver.Solution)
                    cells = ",".join(f"{sheet.getCellRangeByName(at).getValue():.6g}" for at in ("A1", "A2"))
                    options = f"Integer={integer},NonNegative={non_negative}"
                    print(f"{name}\t{options}\t{solver.Success}\t{solver.ResultValue:.6g}\t{solution}\t{cells}")
        names = list(document.NamedRanges.getElementNames()) + list(sheet.NamedRanges.getElementNames())
        print("names\t" + ",".join(names))
        document.close(True)
    finally:
        oracle.kill_office(office)


if __name__ == "__main__":
    main()
