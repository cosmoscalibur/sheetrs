# Workbook compiler

`sheetrs-compile` turns a workbook into a compiled one that calculates, and `sheetrs-cli` builds the executable artifact
around it. The compiled workbook takes values for its inputs, calculates everything again and gives the values of its
outputs; it is the version of the workbook that keeps the business logic and drops what only defines the model.

| Page | Covers |
| --- | --- |
| [Manifest](manifest.md) | The inputs and outputs, their references, and what the compiler detects when nothing is declared |
| [Pruning](pruning.md) | What the compiled workbook keeps: the cone of the outputs, and the sheets that hold it |
| [Compiled form](compiled-form.md) | The binary form of the workbook, the payload that holds it and the artifact |
| [Running](run.md) | Input and output data, the clock and the seed, and the embedded workbook |
| [Command line](cli.md) | `sheetrs manifest`, `compile` and `run`, and the runtime of an artifact |
| [WebAssembly](wasm.md) | The runtime compiled for `wasm32-wasip1` and how an artifact is packaged for it |
| [Acceptance](acceptance.md) | The compiled workbook against the same workbook without compiling it |
