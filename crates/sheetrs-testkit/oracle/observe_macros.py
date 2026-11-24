#!/usr/bin/env python3
"""Observes what LibreOffice does when it loads a document that holds a Basic macro: whether it asks
the interaction handler of the caller to confirm the macros, with which request, and whether the
macros can run, at each macro security level and with each way of loading.

`observe_macros.py <output>`: a line for each level (`0` low to `3` very high), mode of the load
(`default`, `handler`, `never`, `always`) and format (`ods` with a Basic library, `plain` without):
`format<TAB>level<TAB>mode<TAB>requests<TAB>library_loaded<TAB>can_run`.
"""

import importlib.util
import sys
import tempfile
import uuid
import zipfile
from pathlib import Path

import unohelper
from com.sun.star.task import XInteractionHandler

spec = importlib.util.spec_from_file_location("observe_config", Path(__file__).with_name("observe_config.py"))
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
    'script:name="Mod1" script:language="StarBasic">Sub Main\nEnd Sub\n</script:module>'
)


class Handler(unohelper.Base, XInteractionHandler):
    def __init__(self, approve):
        self.requests = []
        self.approve = approve

    def handle(self, request):
        what = request.getRequest()
        self.requests.append(type(what).__name__ if not hasattr(what, "typeName") else what.typeName)
        for choice in request.getContinuations():
            name = choice.__class__.__name__
            if self.approve and "Approve" in str(choice.getTypes()):
                choice.select()
                return
        for choice in request.getContinuations():
            if not self.approve and "Abort" in str(choice.getTypes()):
                choice.select()
                return


def derive(base, out, with_macros):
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
        if with_macros and item.filename == "META-INF/manifest.xml":
            data = data.decode().replace("</manifest:manifest>", entries + "</manifest:manifest>").encode()
        zout.writestr(item, data)
    if with_macros:
        zout.writestr("Basic/script-lc.xml", LIBRARIES)
        zout.writestr("Basic/Lib1/script-lb.xml", LIBRARY)
        zout.writestr("Basic/Lib1/Mod1.xml", MODULE)
    zout.close()


def set_level(context, level):
    provider = context.ServiceManager.createInstanceWithContext(
        "com.sun.star.configuration.ConfigurationProvider", context
    )
    access = provider.createInstanceWithArguments(
        "com.sun.star.configuration.ConfigurationUpdateAccess",
        (oracle.property_value("nodepath", "/org.openoffice.Office.Common/Security/Scripting"),),
    )
    access.setPropertyValue("MacroSecurityLevel", level)
    access.commitChanges()


def main():
    output = sys.argv[1]
    work = Path(tempfile.mkdtemp(prefix="macros_", dir=config.WORK))
    pipe = "p" + uuid.uuid4().hex[:8]
    office = oracle.start_office(work, pipe)
    try:
        context = oracle.connect(office, pipe, work / "soffice.log")
        desktop = context.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", context)
        document = oracle.new_document(desktop)
        base = work / "base.ods"
        document.storeToURL(base.as_uri(), (oracle.property_value("FilterName", oracle.SAVE_FILTERS["ods"]),))
        document.close(True)
        with open(output, "w", encoding="utf-8") as out:
            for with_macros, label in ((True, "ods"), (False, "plain")):
                path = work / f"{label}.ods"
                derive(base, path, with_macros)
                for level in (0, 1, 2, 3):
                    set_level(context, level)
                    for mode in ("default", "handler", "approve", "never", "always"):
                        arguments = [oracle.property_value("Hidden", True)]
                        handler = Handler(mode == "approve")
                        if mode in ("handler", "approve"):
                            arguments.append(oracle.property_value("InteractionHandler", handler))
                        if mode == "never":
                            arguments.append(oracle.property_value("MacroExecutionMode", 0))
                        if mode == "always":
                            arguments.append(oracle.property_value("MacroExecutionMode", 4))
                        document = desktop.loadComponentFromURL(path.as_uri(), "_blank", 0, tuple(arguments))
                        if document is None:
                            out.write(f"{label}\t{level}\t{mode}\t{','.join(dict.fromkeys(handler.requests))}\tnot loaded\t\n")
                            continue
                        loaded = oracle.basic_modules(document)
                        try:
                            libraries = document.BasicLibraries
                            can_run = libraries.isLibraryLoaded("Lib1")
                        except Exception as error:
                            can_run = f"error:{type(error).__name__}"
                        out.write(
                            f"{label}\t{level}\t{mode}\t{','.join(dict.fromkeys(handler.requests))}\t{len(loaded)}\t{can_run}\n"
                        )
                        document.close(True)
    finally:
        oracle.kill_office(office)


main()
