#!/usr/bin/env python3
"""Observes what LibreOffice reports when it loads, hidden, an ODS document whose cell A1 calls
`TWICE`, a function of its Basic library: the default macro security settings of a new profile,
and for each level (`None` keeps the default) and `MacroExecutionMode` of the load (`None` gives
none), `AllowMacroExecution` of the document, the text of A1, and whether the controller of the
frame has an information bar (`XInfobarProvider.hasInfobar`) for each id of `IDS`.

It also looks for the English strings of `STRINGS` in `program/libmergedlo.so` of the installation
(its bytes, not its source) and gives the names of resources (`STR_...`) that lie among them.

`observe_macro_warning.py <output>`: `default<TAB>setting<TAB>value` lines, then
`load<TAB>level=<TAB>mode=<TAB>allow=<TAB>A1=<TAB>bars` lines, then `string<TAB>text<TAB>found`
and `resource<TAB>name` lines.
"""

import importlib.util
import sys
import tempfile
import uuid
import zipfile
from pathlib import Path

spec = importlib.util.spec_from_file_location(
    "observe_config", Path(__file__).with_name("observe_config.py")
)
config = importlib.util.module_from_spec(spec)
spec.loader.exec_module(config)
oracle = config.oracle

LIBRARIES = (
    '<?xml version="1.0" encoding="UTF-8"?><library:libraries xmlns:library="http://openoffice.org/2000/library" '
    'xmlns:xlink="http://www.w3.org/1999/xlink"><library:library library:name="Lib1" library:link="false"/></library:libraries>'
)
LIBRARY = (
    '<?xml version="1.0" encoding="UTF-8"?><library:library xmlns:library="http://openoffice.org/2000/library" '
    'library:name="Lib1" library:readonly="false" library:passwordprotected="false"><library:element library:name="Mod1"/></library:library>'
)
MODULE = (
    '<?xml version="1.0" encoding="UTF-8"?><script:module xmlns:script="http://openoffice.org/2000/script" '
    'script:name="Mod1" script:language="StarBasic">Function TWICE(x)\nTWICE = 2*x\nEnd Function\n</script:module>'
)
STRINGS = [
    "Macros disabled",
    "Macros are disabled due to the Macro Security settings.",
    "Macros in this document are disabled due to the Macro Security settings.",
    "Macros are signed, but the document (containing document events) is not signed.",
    "Macros are signed, but at least one signature has problems.",
    "Execution of macros is disabled for this document.",
    "Show Macros",
    "Show Security Options",
]
IDS = [
    "macro",
    "macros",
    "macrosecurity",
    "readonly",
    "signature",
    "securitywarn",
    "hiddentrackchanges",
    "whatsnew",
]


def derive(base, out):
    zin = zipfile.ZipFile(base)
    zout = zipfile.ZipFile(out, "w")
    entries = (
        '<manifest:file-entry manifest:full-path="Basic/" manifest:media-type="application/binary"/>'
        '<manifest:file-entry manifest:full-path="Basic/Lib1/" manifest:media-type="application/binary"/>'
        '<manifest:file-entry manifest:full-path="Basic/script-lc.xml" manifest:media-type="text/xml"/>'
        '<manifest:file-entry manifest:full-path="Basic/Lib1/script-lb.xml" manifest:media-type="text/xml"/>'
        '<manifest:file-entry manifest:full-path="Basic/Lib1/Mod1.xml" manifest:media-type="text/xml"/>'
    )
    for item in zin.infolist():
        data = zin.read(item.filename)
        if item.filename == "META-INF/manifest.xml":
            data = (
                data.decode()
                .replace("</manifest:manifest>", entries + "</manifest:manifest>")
                .encode()
            )
        zout.writestr(item, data)
    zout.writestr("Basic/script-lc.xml", LIBRARIES)
    zout.writestr("Basic/Lib1/script-lb.xml", LIBRARY)
    zout.writestr("Basic/Lib1/Mod1.xml", MODULE)
    zout.close()


def access(context, update):
    provider = context.ServiceManager.createInstanceWithContext(
        "com.sun.star.configuration.ConfigurationProvider", context
    )
    kind = (
        "com.sun.star.configuration.ConfigurationUpdateAccess"
        if update
        else "com.sun.star.configuration.ConfigurationAccess"
    )
    return provider.createInstanceWithArguments(
        kind,
        (
            oracle.property_value(
                "nodepath", "/org.openoffice.Office.Common/Security/Scripting"
            ),
        ),
    )


def library_strings():
    """The strings of `STRINGS` found in the merged library of the office, and the names of the
    resources about macros that it holds."""
    import re
    import shutil

    program = Path(shutil.which("soffice")).resolve().parent
    data = (program / "libmergedlo.so").read_bytes()
    lines = [f"string\t{text}\t{text.encode() in data}" for text in STRINGS]
    names = sorted(set(re.findall(rb"STR_(?:MACROS|CONTAINS_MACROS)[A-Z_]*", data)))
    lines.extend(f"resource\t{name.decode()}" for name in names)
    return lines


def main():
    out = Path(sys.argv[1])
    work = Path(tempfile.mkdtemp(prefix="macrobar_", dir=config.WORK))
    pipe = "p" + uuid.uuid4().hex[:8]
    office = oracle.start_office(work, pipe)
    lines = []
    try:
        context = oracle.connect(office, pipe, work / "soffice.log")
        node = access(context, False)
        for name in (
            "MacroSecurityLevel",
            "DisableMacrosExecution",
            "BlockUntrustedRefererLinks",
        ):
            try:
                lines.append(f"default\t{name}\t{node.getPropertyValue(name)}")
            except Exception as error:
                lines.append(f"default\t{name}\terror:{type(error).__name__}")
        desktop = context.ServiceManager.createInstanceWithContext(
            "com.sun.star.frame.Desktop", context
        )
        document = oracle.new_document(desktop)
        document.Sheets.getByIndex(0).getCellRangeByName("A1").setFormula("=TWICE(2)")
        base = work / "base.ods"
        document.storeToURL(
            base.as_uri(), (oracle.property_value("FilterName", "calc8"),)
        )
        document.close(True)
        path = work / "macro.ods"
        derive(base, path)
        for level in (None, 0, 1, 2, 3):
            if level is not None:
                update = access(context, True)
                update.setPropertyValue("MacroSecurityLevel", level)
                update.commitChanges()
            for mode in (None, 0, 2, 4):
                arguments = [oracle.property_value("Hidden", True)]
                if mode is not None:
                    arguments.append(oracle.property_value("MacroExecutionMode", mode))
                loaded = desktop.loadComponentFromURL(
                    path.as_uri(), "_blank", 0, tuple(arguments)
                )
                controller = loaded.getCurrentController()
                bars = []
                for ident in IDS:
                    try:
                        bars.append(f"{ident}={controller.hasInfobar(ident)}")
                    except Exception as error:
                        bars.append(f"{ident}=error:{type(error).__name__}")
                try:
                    allow = loaded.AllowMacroExecution
                except Exception as error:
                    allow = f"error:{type(error).__name__}"
                cell = loaded.Sheets.getByIndex(0).getCellRangeByName("A1")
                lines.append(
                    f"load\tlevel={level}\tmode={mode}\tallow={allow}\tA1={cell.getString()}\t{' '.join(bars)}"
                )
                loaded.close(True)
        lines.extend(library_strings())
        out.write_text("\n".join(lines) + "\n", encoding="utf-8")
    finally:
        oracle.kill_office(office)


main()
