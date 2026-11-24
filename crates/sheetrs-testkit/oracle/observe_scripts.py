#!/usr/bin/env python3
"""Observes whether LibreOffice reports the scripts of the `Scripts/` folder of an ODS package and
the scripts that events of `content.xml` call, through the script provider of the document.

`observe_scripts.py <output>` writes one line for each way of looking.
"""

import importlib.util
import sys
import tempfile
import uuid
import zipfile
from pathlib import Path

spec = importlib.util.spec_from_file_location("observe_config", Path(__file__).with_name("observe_config.py"))
config = importlib.util.module_from_spec(spec)
spec.loader.exec_module(config)
oracle = config.oracle

NS = (
    'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" '
    'xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" '
    'xmlns:script="urn:oasis:names:tc:opendocument:xmlns:script:1.0" '
    'xmlns:xlink="http://www.w3.org/1999/xlink" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"'
)


def package(path, with_script, with_event):
    events = (
        '<office:scripts><office:event-listeners>'
        '<script:event-listener script:language="ooo:script" script:event-name="dom:load" '
        'xlink:href="vnd.sun.star.script:x.py$f?language=Python&amp;location=document" xlink:type="simple"/>'
        "</office:event-listeners></office:scripts>"
        if with_event
        else ""
    )
    content = (
        f'<?xml version="1.0"?><office:document-content {NS} office:version="1.4">{events}<office:body><office:spreadsheet>'
        '<table:table table:name="S1"><table:table-row><table:table-cell office:value-type="float" office:value="1"/>'
        "</table:table-row></table:table></office:spreadsheet></office:body></office:document-content>"
    )
    extra = (
        '<manifest:file-entry manifest:full-path="Scripts/" manifest:media-type="application/binary"/>'
        '<manifest:file-entry manifest:full-path="Scripts/python/" manifest:media-type="application/binary"/>'
        '<manifest:file-entry manifest:full-path="Scripts/python/x.py" manifest:media-type="application/binary"/>'
        if with_script
        else ""
    )
    with zipfile.ZipFile(path, "w") as z:
        z.writestr("mimetype", "application/vnd.oasis.opendocument.spreadsheet", zipfile.ZIP_STORED)
        z.writestr(
            "META-INF/manifest.xml",
            '<?xml version="1.0"?><manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.4">'
            '<manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.oasis.opendocument.spreadsheet"/>'
            f'<manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/>{extra}</manifest:manifest>',
        )
        z.writestr("content.xml", content)
        if with_script:
            z.writestr("Scripts/python/x.py", "def f(*args):\n    pass\n")


def names(node, depth=0):
    found = []
    try:
        for child in node.getChildNodes():
            found.append(("  " * depth) + child.getName())
            found.extend(names(child, depth + 1))
    except Exception:
        pass
    return found


def main():
    output = sys.argv[1]
    work = Path(tempfile.mkdtemp(prefix="scripts_", dir=config.WORK))
    pipe = "p" + uuid.uuid4().hex[:8]
    office = oracle.start_office(work, pipe)
    try:
        context = oracle.connect(office, pipe, work / "soffice.log")
        desktop = context.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", context)
        with open(output, "w", encoding="utf-8") as out:
            for label, script, event in (("none", False, False), ("script", True, False), ("event", False, True), ("both", True, True)):
                path = work / f"{label}.ods"
                package(path, script, event)
                document = desktop.loadComponentFromURL(path.as_uri(), "_blank", 0, (oracle.property_value("Hidden", True),))
                try:
                    provider = document.getScriptProvider()
                    listing = names(provider.getRootNode())
                except Exception as error:
                    listing = [f"error {type(error).__name__}"]
                try:
                    events = document.getEvents().getElementNames()
                    bound = [name for name in events if len(document.getEvents().getByName(name)) > 0]
                except Exception as error:
                    bound = [f"error {type(error).__name__}"]
                out.write(f"{label}\tprovider={'|'.join(listing)}\tevents_bound={'|'.join(bound)}\tbasic={oracle.basic_modules(document)}\n")
                document.close(True)
    finally:
        oracle.kill_office(office)


main()
