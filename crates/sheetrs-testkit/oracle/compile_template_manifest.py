#!/usr/bin/env python3
"""Writes a manifest that has the input references of `<manifest.json>` as its outputs.

`compile_template_manifest.py <manifest.json> <output.json>`: `sheetrs run <book> --manifest <output.json>` then prints the values
that the inputs have in the book, which is the input data that `compile_perturb.py` moves.
"""

import json
import sys
from pathlib import Path

manifest = json.loads(Path(sys.argv[1]).read_text())
# The references alone cover the cells of the names, and their keys say where each value goes.
manifest["outputs"] = {"refs": manifest["inputs"].get("refs", [])}
Path(sys.argv[2]).write_text(json.dumps(manifest))
