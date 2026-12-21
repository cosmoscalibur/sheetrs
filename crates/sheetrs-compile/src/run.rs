//! Running a compiled workbook: the inputs go in, what depends on them is calculated and the outputs
//! come out. The clock and the seed are the ones the caller gives, so a run reproduces.

use sheetrs_calc::{Clock, Dependencies, Options, Session};
use sheetrs_core::{Block, Cell, CellPos, Environment, Value, ValueRef, Workbook};

use crate::data::{Data, Scalar, Values};
use crate::manifest::{Input, Manifest, Output};
use crate::payload::{Book, BookFormat, Payload, Section};
use crate::{Error, Now, Target, model};

/// What a run reads from outside the workbook.
#[derive(Debug, Clone, Default)]
pub struct RunOptions {
    /// The moment that `TODAY` and `NOW` give; the one of the manifest, or the local clock, when it is not given.
    pub now: Option<Now>,
    /// The seed of `RAND`, `RANDBETWEEN` and `RANDARRAY`; the one of the manifest, or the generator of the system, when
    /// it is not given.
    pub seed: Option<u64>,
    /// Whether every formula is calculated, as a forced calculation does, and not only what the
    /// inputs change and what is volatile.
    pub all: bool,
}

impl RunOptions {
    /// The options with what the manifest fixes for the ones that are not given: the moment and the seed.
    fn within(&self, manifest: &Manifest) -> Self {
        Self {
            now: self.now.or(manifest.now),
            seed: self.seed.or(manifest.seed),
            all: self.all,
        }
    }
}

/// A cell or a range of the workbook, by the index of its sheet.
#[derive(Debug, Clone)]
struct Place {
    key: String,
    names: Vec<String>,
    sheet: usize,
    first: CellPos,
    last: CellPos,
    range: bool,
}

impl Place {
    fn of(target: &Target, name: Option<&str>, workbook: &Workbook) -> Result<Self, Error> {
        let mut names = vec![target.to_string()];
        names.extend(name.map(str::to_owned));
        Ok(Self {
            key: name.map_or_else(|| target.to_string(), str::to_owned),
            names,
            sheet: target.sheet_index(workbook)?,
            first: target.first,
            last: target.last,
            range: target.range,
        })
    }

    fn rows(&self) -> usize {
        usize::try_from(self.last.row - self.first.row + 1).unwrap_or(usize::MAX)
    }

    fn columns(&self) -> usize {
        usize::try_from(self.last.col - self.first.col + 1).unwrap_or(usize::MAX)
    }
}

fn places_of_inputs(manifest: &Manifest, workbook: &Workbook) -> Result<Inputs, Error> {
    let places = manifest
        .inputs
        .iter()
        .map(|input: &Input| {
            let target = input.target()?;
            Place::of(&target, input.name.as_deref(), workbook)
        })
        .collect::<Result<Vec<_>, Error>>()?;
    Ok(Inputs::new(places))
}

fn places_of_outputs(manifest: &Manifest, workbook: &Workbook) -> Result<Vec<Place>, Error> {
    manifest
        .outputs
        .iter()
        .map(|output: &Output| {
            let target = output.target()?;
            Place::of(&target, output.name.as_deref(), workbook)
        })
        .collect()
}

/// The values of an input as the table of the cells of its place, by rows.
fn table(place: &Place, data: &Data) -> Result<Vec<Vec<Scalar>>, Error> {
    let wrong = |expected: String| Error::InputValue {
        name: place.key.clone(),
        expected,
    };
    let rows = match data {
        Data::Cell(scalar) if !place.range => vec![vec![scalar.clone()]],
        Data::Cell(_) => return Err(wrong(format!("a list of {} rows", place.rows()))),
        Data::Table(rows) => {
            if rows.len() == 1 && place.columns() == 1 && place.rows() > 1 {
                // A flat list for a column.
                rows[0].iter().map(|scalar| vec![scalar.clone()]).collect()
            } else {
                rows.clone()
            }
        }
    };
    if rows.len() != place.rows() || rows.iter().any(|row| row.len() != place.columns()) {
        return Err(wrong(format!(
            "{} rows of {} values",
            place.rows(),
            place.columns()
        )));
    }
    Ok(rows)
}

/// Puts `value` in the cell; returns whether the cell held something else.
fn put(workbook: &mut Workbook, sheet: usize, pos: CellPos, value: &Value) -> Result<bool, Error> {
    let held = workbook.sheets().nth(sheet).map(|view| {
        (
            view.get(pos).map(|cell| cell.to_cell()),
            view.name().to_owned(),
        )
    });
    match held {
        Some((Some(cell), name)) => {
            if cell.formula.is_some() {
                return Err(Error::InputIsFormula(format!(
                    "{name} cell {}:{}",
                    pos.row, pos.col
                )));
            }
            let same = match (&cell.value, value) {
                (Value::Number(a), Value::Number(b)) => a.to_bits() == b.to_bits(),
                (a, b) => a == b,
            };
            if same {
                return Ok(false);
            }
            workbook.set_result(sheet, pos, value)?;
            Ok(true)
        }
        Some((None, _)) if *value != Value::Empty => {
            let block = Block {
                cells: vec![(
                    pos,
                    Cell {
                        value: value.clone(),
                        formula: None,
                        stale: false,
                    },
                )],
                ..Block::default()
            };
            workbook.write_block(sheet, pos, pos, &block)?;
            Ok(true)
        }
        _ => Ok(false),
    }
}

/// By sheet and column, the first and last row of each input that crosses it and its place.
type Columns = std::collections::HashMap<(usize, u32), Vec<(u32, u32, usize)>>;

/// The inputs, found by their name or by a cell they hold.
struct Inputs {
    places: Vec<Place>,
    /// By name or reference, to the place.
    named: std::collections::HashMap<String, usize>,
    /// By sheet and column, the rows of each input that is not wide, in order, and the place.
    columns: Columns,
    /// The places that are wide, which are looked through one by one.
    wide: Vec<usize>,
}

/// An input that is wider than this many columns is not indexed by column.
const WIDE: u32 = 64;

impl Inputs {
    fn new(places: Vec<Place>) -> Self {
        let mut named = std::collections::HashMap::new();
        let mut columns: Columns = std::collections::HashMap::new();
        let mut wide = Vec::new();
        for (index, place) in places.iter().enumerate() {
            for name in &place.names {
                named.entry(name.clone()).or_insert(index);
            }
            if place.last.col - place.first.col >= WIDE {
                wide.push(index);
                continue;
            }
            for col in place.first.col..=place.last.col {
                columns.entry((place.sheet, col)).or_default().push((
                    place.first.row,
                    place.last.row,
                    index,
                ));
            }
        }
        for rows in columns.values_mut() {
            rows.sort_unstable();
        }
        Self {
            places,
            named,
            columns,
            wide,
        }
    }

    /// The input whose rectangle holds the whole of `target`.
    fn holding(&self, sheet: usize, target: &Target) -> Option<usize> {
        let holds = |index: usize| {
            let place = &self.places[index];
            place.sheet == sheet
                && place.first.row <= target.first.row
                && place.first.col <= target.first.col
                && target.last.row <= place.last.row
                && target.last.col <= place.last.col
        };
        if let Some(rows) = self.columns.get(&(sheet, target.first.col)) {
            let end = rows.partition_point(|(first, ..)| *first <= target.first.row);
            if let Some(found) = rows[..end].iter().rev().find(|(_, _, index)| holds(*index)) {
                return Some(found.2);
            }
        }
        self.wide.iter().copied().find(|index| holds(*index))
    }
}

/// The place that a name or a reference of the input data stands for: an input by its name or
/// its reference, or the cells of a reference inside the rectangle of an input.
fn locate(workbook: &Workbook, inputs: &Inputs, name: &str) -> Result<Place, Error> {
    if let Some(index) = inputs.named.get(name) {
        return Ok(inputs.places[*index].clone());
    }
    let target = Target::parse(name).map_err(|_| Error::UnknownInput(name.to_owned()))?;
    let sheet = target
        .sheet_index(workbook)
        .map_err(|_| Error::UnknownInput(name.to_owned()))?;
    inputs
        .holding(sheet, &target)
        .ok_or_else(|| Error::UnknownInput(name.to_owned()))?;
    Ok(Place {
        key: name.to_owned(),
        names: vec![name.to_owned()],
        sheet,
        first: target.first,
        last: target.last,
        range: target.range,
    })
}

/// Puts the given values in the cells of the inputs; returns the cells that changed, each as a
/// sheet and a first and last cell.
fn apply(workbook: &mut Workbook, inputs: &Inputs, given: &Values) -> Result<Vec<Changed>, Error> {
    let mut changed = Vec::new();
    for (name, data) in &given.0 {
        let place = locate(workbook, inputs, name)?;
        let rows = table(&place, data)?;
        for (row, values) in (place.first.row..).zip(&rows) {
            for (col, scalar) in (place.first.col..).zip(values) {
                let pos = CellPos { row, col };
                if put(workbook, place.sheet, pos, &scalar.to_value())? {
                    changed.push((place.sheet, pos, pos));
                }
            }
        }
    }
    Ok(changed)
}

/// A cell that an input changed: its sheet, and the first and last cell of the rectangle.
type Changed = (usize, CellPos, CellPos);

/// Gives the workbook what the volatile functions read from outside it.
fn configure(workbook: &mut Workbook, options: &RunOptions) {
    workbook.set_environment(Environment {
        seed: options.seed,
        ..Environment::default()
    });
}

/// The clock of a run: the moment given, or the one of the manifest, or the local clock.
fn choose_clock(
    manifest: &Manifest,
    options: &RunOptions,
    workbook: &Workbook,
) -> Result<Clock, Error> {
    options
        .now
        .or(manifest.now)
        .unwrap_or(Now::Local)
        .clock(workbook.date_system())
}

/// What a workbook that is read from its file does after the inputs are put in: the formulas that
/// read a changed cell are flagged, and what is pending is calculated, as it is when the file is
/// opened: the formulas the file does not trust, the volatile ones and those that read them.
fn calculate_pending(
    workbook: &mut Workbook,
    changed: &[Changed],
    manifest: &Manifest,
    options: &RunOptions,
) -> Result<sheetrs_calc::Report, Error> {
    let options = &options.within(manifest);
    configure(workbook, options);
    let mut session = Session::new();
    if !options.all {
        for (sheet, pos) in session.formulas_that_read_any(workbook, changed) {
            workbook.mark_formula_stale(sheet, pos)?;
        }
    }
    let now = choose_clock(manifest, options, workbook)?;
    Ok(session.recalculate(
        workbook,
        Options {
            now,
            all: options.all,
        },
    )?)
}

/// A compiled workbook, ready to take inputs.
pub struct Program {
    manifest: Manifest,
    workbook: Workbook,
    dependencies: Dependencies,
    last: Option<sheetrs_calc::Report>,
    inputs: Inputs,
    outputs: Vec<Place>,
    book: Option<Book>,
}

impl Program {
    /// Loads what an artifact carries.
    ///
    /// # Errors
    ///
    /// [`Error::Manifest`] and the errors of [`Manifest::from_json`] for a manifest that does not
    /// read, and [`Error::Corrupt`] for a compiled form that does not.
    pub fn load(payload: &Payload) -> Result<Self, Error> {
        let manifest = Manifest::from_json(&payload.manifest)?;
        let workbook = model::decode(&payload.model)?;
        let dependencies = match &payload.graph {
            Some(bytes) => Dependencies::from_bytes(bytes, workbook.sheets().len())
                .ok_or(Error::Corrupt("the dependencies are not valid"))?,
            None => Dependencies::of(&workbook),
        };
        let inputs = places_of_inputs(&manifest, &workbook)?;
        let outputs = places_of_outputs(&manifest, &workbook)?;
        Ok(Self {
            manifest,
            workbook,
            dependencies,
            last: None,
            inputs,
            outputs,
            book: payload.book.clone(),
        })
    }

    /// Loads what an artifact carries from the bytes of its payload, one part at a time, so that
    /// the memory of a part is free before the next is read. The original workbook is read only
    /// when `with_book` says so.
    ///
    /// # Errors
    ///
    /// As [`Program::load`].
    pub fn load_bytes(bytes: &[u8], with_book: bool) -> Result<Self, Error> {
        let manifest = Manifest::from_json(
            &Payload::section(bytes, Section::Manifest)?.ok_or(Error::Corrupt("no manifest"))?,
        )?;
        let workbook = model::decode(
            &Payload::section(bytes, Section::Model)?.ok_or(Error::Corrupt("no compiled form"))?,
        )?;
        let dependencies = match Payload::section(bytes, Section::Graph)? {
            Some(graph) => Dependencies::from_bytes(&graph, workbook.sheets().len())
                .ok_or(Error::Corrupt("the dependencies are not valid"))?,
            None => Dependencies::of(&workbook),
        };
        let inputs = places_of_inputs(&manifest, &workbook)?;
        let outputs = places_of_outputs(&manifest, &workbook)?;
        Ok(Self {
            manifest,
            workbook,
            dependencies,
            last: None,
            inputs,
            outputs,
            book: if with_book {
                Payload::book(bytes)?
            } else {
                None
            },
        })
    }

    /// What the program takes and gives.
    #[must_use]
    pub fn manifest(&self) -> &Manifest {
        &self.manifest
    }

    /// The inputs with the values they have now: the ones of the compiled workbook, or the ones of
    /// the last run. It is the input data of a run that changes nothing.
    #[must_use]
    pub fn inputs(&self) -> Values {
        Values(
            self.inputs
                .places
                .iter()
                .map(|place| (place.key.clone(), read(&self.workbook, place)))
                .collect(),
        )
    }

    /// The original workbook, when the artifact carries it.
    #[must_use]
    pub fn book(&self) -> Option<&Book> {
        self.book.as_ref()
    }

    /// Puts `inputs` in the workbook, calculates what depends on the ones that changed (and the
    /// volatile formulas, which are always pending) and gives the outputs. An input that is not
    /// given keeps the value it has, which is the one of the compiled workbook or the one of the
    /// last run.
    ///
    /// # Errors
    ///
    /// [`Error::UnknownInput`] for a value that no input answers to, [`Error::InputValue`] for
    /// one that does not fit its input and [`Error::Calculation`] when the calculation fails.
    pub fn run(&mut self, inputs: &Values, options: &RunOptions) -> Result<Values, Error> {
        let changed = apply(&mut self.workbook, &self.inputs, inputs)?;
        let options = &options.within(&self.manifest);
        configure(&mut self.workbook, options);
        let now = choose_clock(&self.manifest, options, &self.workbook)?;
        self.last = Some(if options.all {
            self.dependencies.recalculate_all(&mut self.workbook, now)?
        } else {
            self.dependencies
                .recalculate_inputs(&mut self.workbook, &changed, now)?
        });
        Ok(self.outputs())
    }

    /// The outputs with the values they have now: the ones of the compiled workbook, or the ones
    /// of the last run.
    #[must_use]
    pub fn outputs(&self) -> Values {
        Values(
            self.outputs
                .iter()
                .map(|place| (place.key.clone(), read(&self.workbook, place)))
                .collect(),
        )
    }

    /// The macro warning of the compiled workbook: its macro modules travel with it, and the
    /// warning is given when a formula that survived the pruning calls a macro.
    #[must_use]
    pub fn security_warning(&self) -> Option<sheetrs_core::SecurityWarning> {
        macro_warning(&self.workbook)
    }

    /// What the last [`Program::run`] calculated.
    #[must_use]
    pub fn report(&self) -> Option<&sheetrs_calc::Report> {
        self.last.as_ref()
    }

    /// Runs as [`Program::run`] and gives the workbook to write: the file that the artifact
    /// carries, with the values of the compiled workbook laid over it. The file keeps what no
    /// calculation reads (styles, validations, notes and the other parts of the package) as it
    /// held it.
    ///
    /// # Errors
    ///
    /// [`Error::NotEmbedded`] when the artifact carries no workbook, [`Error::Book`] when the
    /// workbook it carries does not read, and those of [`Program::run`].
    pub fn run_book(&mut self, inputs: &Values, options: &RunOptions) -> Result<Workbook, Error> {
        let mut template = read_book(self.book.as_ref().ok_or(Error::NotEmbedded)?)?;
        self.run(inputs, options)?;
        lay_values(&mut template, &self.workbook)?;
        Ok(template)
    }
}

/// Whether two values of a cell are the same bit for bit.
fn same_value(a: &Value, b: &Value) -> bool {
    match (a, b) {
        (Value::Number(a), Value::Number(b)) => a.to_bits() == b.to_bits(),
        (a, b) => a == b,
    }
}

/// Puts into `template` the values that `state` holds: a cell that `state` has takes its value,
/// and a value of the template that `state` no longer has is emptied. A cell of `state` that is
/// stale is the one the file held, so the template already has it.
fn lay_values(template: &mut Workbook, state: &Workbook) -> Result<(), Error> {
    for (sheet, view) in state.sheets().enumerate() {
        for (pos, cell) in view.cells_by_column() {
            if cell.stale {
                continue;
            }
            let value = cell.to_cell().value;
            let held = template
                .sheets()
                .nth(sheet)
                .and_then(|found| found.get(pos).map(|held| held.to_cell()));
            match held {
                Some(held) if held.formula.is_none() && same_value(&held.value, &value) => {}
                Some(_) => {
                    template.set_result(sheet, pos, &value)?;
                }
                None if value != Value::Empty => {
                    let block = Block {
                        cells: vec![(
                            pos,
                            Cell {
                                value,
                                formula: None,
                                stale: false,
                            },
                        )],
                        ..Block::default()
                    };
                    template.write_block(sheet, pos, pos, &block)?;
                }
                None => {}
            }
        }
        let gone: Vec<CellPos> = template
            .sheets()
            .nth(sheet)
            .map(|found| {
                found
                    .cells_by_column()
                    .filter(|(pos, held)| {
                        held.formula.is_none()
                            && !matches!(held.value, ValueRef::Empty)
                            && view.get(*pos).is_none()
                    })
                    .map(|(pos, _)| pos)
                    .collect()
            })
            .unwrap_or_default();
        for pos in gone {
            template.set_result(sheet, pos, &Value::Empty)?;
        }
    }
    Ok(())
}

/// The macro warning of `workbook`: given when a formula or a defined name calls a macro, which the engine never runs,
/// in a workbook that holds macro modules.
#[must_use]
pub fn macro_warning(workbook: &Workbook) -> Option<sheetrs_core::SecurityWarning> {
    if crate::plan::uses_macro(workbook, None) {
        workbook.security_warning()
    } else {
        None
    }
}

/// Runs the flow of a runtime that opens a workbook: the workbook, which the caller has read, gets the inputs and what
/// is pending is calculated. The outputs of `manifest` are read from the workbook that it gives back, with
/// [`read_outputs`].
///
/// # Errors
///
/// [`Error::Manifest`] when an input does not name a place of the workbook or names one of the workbook that is not one
/// (see [`Manifest::resolve`]), and the errors of the calculation.
pub fn run_workbook(
    manifest: &Manifest,
    mut workbook: Workbook,
    inputs: &Values,
    options: &RunOptions,
) -> Result<(Workbook, sheetrs_calc::Report), Error> {
    let manifest = &manifest.resolve(&workbook)?;
    let places = places_of_inputs(manifest, &workbook)?;
    let changed = apply(&mut workbook, &places, inputs)?;
    let report = calculate_pending(&mut workbook, &changed, manifest, options)?;
    Ok((workbook, report))
}

/// The values of the outputs of `manifest` in `workbook`.
///
/// # Errors
///
/// [`Error::Manifest`] when an output does not name a place of the workbook or names one of the workbook that is not one
/// (see [`Manifest::resolve`]).
pub fn read_outputs(manifest: &Manifest, workbook: &Workbook) -> Result<Values, Error> {
    let outputs = places_of_outputs(&manifest.resolve(workbook)?, workbook)?;
    Ok(Values(
        outputs
            .iter()
            .map(|place| (place.key.clone(), read(workbook, place)))
            .collect(),
    ))
}

/// What a compiled run is the same as: [`run_workbook`] and [`read_outputs`] on the workbook as it was read, with the
/// manifest as its JSON.
///
/// # Errors
///
/// [`Error::Manifest`] and those of [`Program::run`].
pub fn reference_run(
    manifest: &[u8],
    workbook: Workbook,
    inputs: &Values,
    options: &RunOptions,
) -> Result<(Values, sheetrs_calc::Report), Error> {
    let manifest = Manifest::from_json(manifest)?;
    let (workbook, report) = run_workbook(&manifest, workbook, inputs, options)?;
    Ok((read_outputs(&manifest, &workbook)?, report))
}

fn read(workbook: &Workbook, place: &Place) -> Data {
    let Some(view) = workbook.sheets().nth(place.sheet) else {
        return Data::Cell(Scalar::Empty);
    };
    let cell = |row, col| {
        view.get(CellPos { row, col })
            .map_or(Scalar::Empty, |cell| Scalar::of(&cell.value))
    };
    if place.range {
        Data::Table(
            (place.first.row..=place.last.row)
                .map(|row| {
                    (place.first.col..=place.last.col)
                        .map(|col| cell(row, col))
                        .collect()
                })
                .collect(),
        )
    } else {
        Data::Cell(cell(place.first.row, place.first.col))
    }
}

/// Reads the workbook of a file.
///
/// # Errors
///
/// [`Error::Book`] when it does not read.
pub fn read_book(book: &Book) -> Result<Workbook, Error> {
    let source = std::io::Cursor::new(book.bytes.as_slice());
    let fail = |error: &dyn std::fmt::Display| Error::Book(error.to_string());
    match book.format {
        BookFormat::Xlsx => sheetrs_xlsx::read(source).map_err(|error| fail(&error)),
        BookFormat::Ods => sheetrs_ods::read(source).map_err(|error| fail(&error)),
        BookFormat::Csv => sheetrs_csv::read(
            book.bytes.as_slice(),
            &book.sheet,
            &sheetrs_csv::Options::comma_separated(),
        )
        .map_err(|error| fail(&error)),
    }
}

/// Writes `workbook` to `path` in `format`. A delimited text file holds one sheet, so a workbook
/// with several is written as one file for each, named as `LibreOffice` names the files of an
/// export of every sheet: the stem of the path, `-` and the name of the sheet (`out-Sheet2.csv`).
///
/// # Errors
///
/// [`Error::Format`] when the format cannot hold the workbook and [`Error::Io`] when a file
/// cannot be written.
pub fn write_book(
    workbook: &Workbook,
    format: BookFormat,
    path: &std::path::Path,
) -> Result<(), Error> {
    match format {
        BookFormat::Xlsx => sheetrs_xlsx::write(workbook, std::fs::File::create(path)?)
            .map_err(|error| Error::Format(format!("XLSX: {error}"))),
        BookFormat::Ods => sheetrs_ods::write(workbook, std::fs::File::create(path)?)
            .map_err(|error| Error::Format(format!("ODS: {error}"))),
        BookFormat::Csv => {
            let options = sheetrs_csv::WriteOptions::default();
            let count = workbook.sheets().len();
            for (index, view) in workbook.sheets().enumerate() {
                let target = if count == 1 {
                    path.to_path_buf()
                } else {
                    let stem = path
                        .file_stem()
                        .map_or_else(String::new, |stem| stem.to_string_lossy().into_owned());
                    let extension = path.extension().map_or_else(String::new, |extension| {
                        format!(".{}", extension.to_string_lossy())
                    });
                    // A separator of paths would make the name of the sheet a directory.
                    let name = view.name().replace(['/', '\\'], "_");
                    path.with_file_name(format!("{stem}-{name}{extension}"))
                };
                sheetrs_csv::write(workbook, index, &options, std::fs::File::create(target)?)
                    .map_err(|error| Error::Format(format!("CSV: {error}")))?;
            }
            Ok(())
        }
    }
}
