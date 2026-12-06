# XLSX macros

## Observations

| Behaviour | Test |
| --- | --- |
| The project of the relationship of type `vbaProject` is a compound file whose `VBA/dir` stream lists the modules; each is a Basic module of a library called as the project, `Standard` when the project has no name. The `PROJECT` stream, the stream of each module and the code are not what decides: a module the `dir` stream lists without a stream of its own is listed, and one listed only in `PROJECT` is not. A module listed twice is one module, and names that differ only in case are two. Reference records in the `dir` stream, and a `dir` stream long enough to take sectors of its own and several chunks, do not change the list. | `vba_projects` in `sheetrs-xlsx` |
| A file that is not a compound file, and a project without modules, list none. | `vba_projects` in `sheetrs-xlsx` |
| The code page of `PROJECTCODEPAGE` decodes the code of the modules as the office decodes it in the code pages of one byte 874, 1250, 1251, 1253 to 1258 and 10000 (Macintosh Roman), and those of two bytes 932, 936, 949 and 950, from the codecs of Python, which are built from the mapping tables that Unicode publishes, with the single bytes that the office decodes otherwise: in 932, 0x80 is `\`, 0xA0 a no-break space and 0xFD to 0xFF `©`, `™` and `…`, and in 936 0x80 is `€` (`gen_codepage_data.py` of `sheetrs-testkit` writes them to `crates/sheetrs-xlsx/data`). A pair of bytes that the code page defines is its character, a byte it defines alone is its character, and a byte it leaves undefined is U+FFFD, as every byte above 0x7F of 874, 1251, 1253 and 1255 shows. | `code_of_the_modules_as_the_oracle` (oracle, a project in each of those code pages) in `sheetrs-xlsx` and the tests of `codepage.rs` |
| The code of a module is the stream that its `MODULESTREAMNAME` record names, decompressed from the offset of its `MODULEOFFSET` record (the compiled code before it is skipped), in the code page of `PROJECTCODEPAGE`, with its `Attribute` lines and its line ends as stored; the code of a module without its stream is empty, as in the office. The office gives the same code in its Basic library without the `Attribute` lines, with line feeds, after the lines `Rem Attribute VBA_ModuleType=VBAModule` and `Option VBASupport 1`, and with a line feed more at the end when the code is not empty. | `code_of_the_modules` and `code_of_the_modules_as_the_oracle` (oracle) in `sheetrs-xlsx` |

## Open defects

- The projects of the tests are built from the public layouts of the compound file and of the
  project, because LibreOffice saves no VBA project. Protected and signed projects, and projects
  with a performance cache, have not been compared. Stage 0.5.0: open by decision of the maintainer, since Excel
  is the only source of such projects.
- The reader does not look at a project of more than 64 MiB, at a `dir` stream of more than
  16 MiB of text, or at a compound file whose header lies about its sectors; it lists no module
  for them. The limits of LibreOffice are not known.
- The code of the modules of a project is read up to 16 MiB in all; the modules after that limit have empty code.
  The limit of LibreOffice is not known (M1 model).
- A code page without a table (any other than 1252, 65001 and those of the row of code pages above) is read as
  Latin-1, and UTF-8 (65001) is read as UTF-8 with the replacement of a broken sequence; the office was not compared
  on them (M1 model).
- `Workbook::macro_code` keeps the code as stored, where the office gives it changed (the row above): the checks of
  VBA are about the code that the project holds, `Attribute` lines included (a recorded macro, the name of a
  module).
- XLM macro sheets are read as sheets and not listed. Blocked: no producer that the project has (LibreOffice saves no macro sheets) makes one, and a hand-written `xl/macrosheets` part would measure the writer of the test and not a file from Excel. Stage 0.5.0: open by decision of the maintainer, since Excel is the only source of such a file.
