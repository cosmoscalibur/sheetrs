# XLSX macros

## Observations

| Behaviour | Test |
| --- | --- |
| The project of the relationship of type `vbaProject` is a compound file whose `VBA/dir` stream lists the modules; each is a Basic module of a library called as the project, `Standard` when the project has no name. The `PROJECT` stream, the stream of each module and the code are not what decides: a module the `dir` stream lists without a stream of its own is listed, and one listed only in `PROJECT` is not. A module listed twice is one module, and names that differ only in case are two. Reference records in the `dir` stream, and a `dir` stream long enough to take sectors of its own and several chunks, do not change the list. | `vba_projects` in `sheetrs-xlsx` |
| A file that is not a compound file, and a project without modules, list none. | `vba_projects` in `sheetrs-xlsx` |
| The code of a module is the stream that its `MODULESTREAMNAME` record names, decompressed from the offset of its `MODULEOFFSET` record (the compiled code before it is skipped), in the code page of `PROJECTCODEPAGE`, with its `Attribute` lines and its line ends as stored; the code of a module without its stream is empty, as in the office. The office gives the same code in its Basic library without the `Attribute` lines, with line feeds, after the lines `Rem Attribute VBA_ModuleType=VBAModule` and `Option VBASupport 1`, and with a line feed more at the end when the code is not empty. | `code_of_the_modules` and `code_of_the_modules_as_the_oracle` (oracle) in `sheetrs-xlsx` |

## Open defects

- The projects of the tests are built from the public layouts of the compound file and of the
  project, because LibreOffice saves no VBA project. Protected and signed projects, and projects
  with a performance cache, have not been compared.
- The reader does not look at a project of more than 64 MiB, at a `dir` stream of more than
  16 MiB of text, or at a compound file whose header lies about its sectors; it lists no module
  for them. The limits of LibreOffice are not known.
- The code of the modules of a project is read up to 16 MiB in all; the modules after that limit have empty code.
  The limit of LibreOffice is not known (M1 model).
- The code of a module is decoded from Windows-1252 and UTF-8 (code pages 1252 and 65001); any other code page is
  read as Latin-1. Stage M1 model: the projects of the tests are in 1252 and no other was measured.
- `Workbook::macro_code` keeps the code as stored, where the office gives it changed (the row above): the checks of
  VBA are about the code that the project holds, `Attribute` lines included (a recorded macro, the name of a
  module).
- XLM macro sheets are read as sheets and not listed. Blocked: no producer that the project has (LibreOffice saves no macro sheets) makes one, and a hand-written `xl/macrosheets` part would measure the writer of the test and not a file from Excel.
