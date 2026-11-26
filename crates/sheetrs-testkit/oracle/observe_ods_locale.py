"""Prints the character locale that LibreOffice gives to the first cell of the first sheet of each ODS.

`observe_ods_locale.py <book.ods>...`, run in the container (`scripts/oracle-run.sh`): the language and
country that the office takes from the default style of cells of `styles.xml`.
"""

import importlib.util
import sys
import tempfile
import uuid
from pathlib import Path

spec = importlib.util.spec_from_file_location("oracle", Path(__file__).with_name("oracle.py"))
oracle = importlib.util.module_from_spec(spec); spec.loader.exec_module(oracle)
from com.sun.star.beans import PropertyValue
work = Path(tempfile.mkdtemp(prefix="odsloc_"))
pipe = "p" + uuid.uuid4().hex[:8]
office = oracle.start_office(work, pipe)
try:
    context = oracle.connect(office, pipe, work / "soffice.log")
    desktop = context.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", context)
    for path in sys.argv[1:]:
        p = PropertyValue(); p.Name = "Hidden"; p.Value = True
        doc = desktop.loadComponentFromURL("file://" + path, "_blank", 0, (p,))
        sheet = doc.Sheets.getByIndex(0)
        cell = sheet.getCellByPosition(0, 0)
        loc = cell.CharLocale
        print(Path(path).name, "CharLocale", loc.Language, loc.Country, flush=True)
        doc.close(True)
finally:
    oracle.kill_office(office)
