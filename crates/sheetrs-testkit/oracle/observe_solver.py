#!/usr/bin/env python3
"""Observes the solvers that `LibreOffice` offers, on a small linear problem.

`observe_solver.py` prints one line per implementation of `com.sun.star.sheet.Solver`, in the
order the office lists them: `implementation<TAB>properties<TAB>success<TAB>result<TAB>solution`, with
`unavailable:<reason>` where the implementation cannot be created. The problem maximizes
`3*A1+2*A2` with `A1+A2 <= 4` and `A1 <= 3`.
"""

import importlib.util
import tempfile
import uuid
from pathlib import Path

spec = importlib.util.spec_from_file_location("oracle", Path(__file__).with_name("oracle.py"))
oracle = importlib.util.module_from_spec(spec)
spec.loader.exec_module(oracle)

import uno
from com.sun.star.sheet import SolverConstraint
from com.sun.star.sheet.SolverConstraintOperator import LESS_EQUAL
from com.sun.star.table import CellAddress

WORK = Path(oracle.os.environ.get("SHEETRS_WORK", "/home/cosmoscalibur/.cache/sheetrs-work"))


def address(column, row):
    found = CellAddress()
    found.Sheet, found.Column, found.Row = 0, column, row
    return found


def main():
    work = Path(tempfile.mkdtemp(prefix="solver_", dir=WORK))
    pipe = "p" + uuid.uuid4().hex[:8]
    office = oracle.start_office(work, pipe)
    try:
        context = oracle.connect(office, pipe, work / "soffice.log")
        manager = context.ServiceManager
        desktop = manager.createInstanceWithContext("com.sun.star.frame.Desktop", context)
        enumeration = manager.createContentEnumeration("com.sun.star.sheet.Solver")
        names = []
        while enumeration.hasMoreElements():
            names.append(enumeration.nextElement().getImplementationName())
        document = desktop.loadComponentFromURL(
            "private:factory/scalc", "_blank", 0, (oracle.property_value("Hidden", True),)
        )
        sheet = document.Sheets.getByIndex(0)
        sheet.getCellRangeByName("B1").setFormula("=3*A1+2*A2")
        sheet.getCellRangeByName("B2").setFormula("=A1+A2")
        sheet.getCellRangeByName("B3").setFormula("=A1")
        for name in names:
            try:
                solver = manager.createInstance(name)
            except Exception as error:
                print(f"{name}\tunavailable:{str(error).splitlines()[0]}")
                continue
            solver.Document = document
            solver.Objective = address(1, 0)
            solver.Variables = (address(0, 0), address(0, 1))
            first, second = SolverConstraint(), SolverConstraint()
            first.Left, first.Operator, first.Right = address(1, 1), LESS_EQUAL, 4.0
            second.Left, second.Operator, second.Right = address(1, 2), LESS_EQUAL, 3.0
            solver.Constraints = (first, second)
            solver.Maximize = True
            properties = ",".join(p.Name for p in solver.getPropertySetInfo().getProperties())
            solver.solve()
            solution = ",".join(f"{value:.6g}" for value in solver.Solution)
            print(f"{name}\t{properties}\t{solver.Success}\t{solver.ResultValue:.6g}\t{solution}")
        document.close(True)
    finally:
        oracle.kill_office(office)


if __name__ == "__main__":
    main()
