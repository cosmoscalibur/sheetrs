//! Replacing a text in the cells that some references cover.

use sheetrs_formula::{
    Dialect, close_brackets, continues_name, parse_as_loaded, parse_typed, print, translate,
    unreadable_error,
};
use std::borrow::Cow;
use std::collections::HashSet;

use sheetrs_core::{CellPos, Value, Workbook};
use sheetrs_formula::Context;

use crate::find::{SearchedText, read_text, skips_row};
use crate::headers;
use crate::matcher::Matcher;
use crate::reference::regions;
use crate::texts::{Reader, dialect, unshare};
use crate::typed_style;
use crate::{Error, Reference, Search, SearchIn};

/// What one cell becomes.
enum Edit {
    /// A formula with the text it is given, which is calculated again.
    Formula(String),
    /// A constant, where `had_formula` tells that the cell held a formula.
    Constant {
        value: Value,
        had_formula: bool,
        /// The format that what was typed gives a cell of the General one.
        format: Option<Cow<'static, str>>,
    },
}

/// The edits of the cells of one sheet.
struct SheetEdits {
    index: usize,
    has_groups: bool,
    edits: Vec<(CellPos, Edit)>,
}

/// Replaces `search.text` by `replacement` in the cells covered by `within`, and returns how many
/// cells changed.
///
/// A cell is found as [`find`](crate::find) finds it. It is replaced whole when
/// [`Search::matching`] is [`Matching::Whole`](crate::Matching::Whole) and in every match otherwise; a regular expression
/// expands `&` and `$n` in `replacement` (see [`Syntax::Regex`](crate::Syntax::Regex)). The text
/// that results is read as it would be typed: a number, a date (one without a year takes that of
/// `now`) or a time is its number, an empty text empties the cell and any other text is text, and
/// the text of a formula that no longer starts with `=` is read so too. A cell with the Text
/// format keeps the text as it is. Cells of an array formula do not change. The formulas that read a
/// cell that changed are marked to calculate again. Everything is checked before anything
/// changes, so an error leaves the workbook holding what it held (its shared formulas may have
/// been written out as the text they stand for, which is the same content).
///
/// # Errors
///
/// [`Error::NoSuchSheet`] when a reference names a sheet that is not there, for a defined name
/// [`Error::NoSuchName`] when it is not defined and [`Error::NotARange`] when it does not point at
/// a range, [`Error::SharedFormula`] when a shared formula cannot be read and
/// [`Error::NotCalculated`] when a formula that [`SearchIn::Values`] looks at has no calculated
/// result.
pub fn find_replace(
    workbook: &mut Workbook,
    within: &[Reference],
    search: &Search,
    replacement: &str,
    now: sheetrs_calc::Clock,
) -> Result<usize, Error> {
    headers::follow(workbook, |workbook| {
        replace_in(workbook, within, search, replacement, now)
    })
}

/// [`find_replace`], with the columns of the tables left as they are named.
fn replace_in(
    workbook: &mut Workbook,
    within: &[Reference],
    search: &Search,
    replacement: &str,
    now: sheetrs_calc::Clock,
) -> Result<usize, Error> {
    let (now, _) = now.serial(workbook.date_system())?;
    let regions = regions(workbook, within)?;
    let Some(matcher) = Matcher::new(search) else {
        return Ok(0);
    };
    let replacing = Replacing {
        search,
        matcher: &matcher,
        replacement,
        now,
    };
    let sheets = collect(workbook, &regions, &replacing)?;
    let mut cells: Vec<(usize, CellPos, CellPos)> = Vec::new();
    let changed = if search.look_in == SearchIn::Values && cascades(workbook, &regions, &sheets) {
        replace_cell_by_cell(workbook, &regions, &replacing, &mut cells)?
    } else {
        apply(workbook, sheets, &mut cells)?
    };
    // The formulas that read a cell that changed calculate again, and no others.
    for (sheet, pos) in sheetrs_calc::Session::new().formulas_that_read_any(workbook, &cells) {
        workbook.mark_formula_stale(sheet, pos)?;
    }
    Ok(changed)
}

/// Writes the edits and gives the cells that changed, and how many.
fn apply(
    workbook: &mut Workbook,
    sheets: Vec<SheetEdits>,
    cells: &mut Vec<(usize, CellPos, CellPos)>,
) -> Result<usize, Error> {
    let mut changed = 0;
    for SheetEdits {
        index,
        has_groups,
        edits,
    } in sheets
    {
        let formulas = edits.iter().any(|(_, edit)| match edit {
            Edit::Formula(_) => true,
            Edit::Constant { had_formula, .. } => *had_formula,
        });
        if formulas && has_groups {
            // The cells that stay must not depend on the text of one that changes.
            unshare(workbook, index)?;
        }
        for (pos, edit) in edits {
            match edit {
                Edit::Formula(text) => {
                    workbook.set_formula_text(index, pos, &text, true)?;
                }
                Edit::Constant {
                    value,
                    had_formula,
                    format,
                } => {
                    if had_formula {
                        workbook.clear_formula(index, pos)?;
                    }
                    workbook.set_result(index, pos, &value)?;
                    if let Some(code) = format {
                        typed_style::give_format(workbook, index, pos, &code);
                    }
                }
            }
            cells.push((index, pos, pos));
            changed += 1;
        }
    }
    Ok(changed)
}

/// The edit that types `replaced`, which is no formula, into a cell, of the Text format when
/// `text_cell`, on the serial date `now`.
fn constant(
    workbook: &Workbook,
    replaced: &str,
    (text_cell, had_formula): (bool, bool),
    now: f64,
) -> Edit {
    let value = if text_cell && !replaced.is_empty() {
        Value::Text(replaced.into())
    } else {
        sheetrs_formula::typed_input(replaced, workbook.locale(), workbook.date_system(), now)
    };
    let format = matches!(value, Value::Number(_))
        .then(|| sheetrs_formula::typed_format(replaced, workbook.locale()))
        .flatten();
    Edit::Constant {
        value,
        had_formula,
        format,
    }
}

/// The text that a workbook of `dialect` keeps for the formula that is typed as `typed`, after
/// its `=`, in the syntax that the office shows: a sheet before a point and arguments separated by
/// `;` or `,`. A text that cannot be read is a formula too, as the office writes such a text, when
/// that formula has an error to show. `None` for any other text.
fn typed_formula(typed: &str, dialect: Dialect, context: Context<'_>) -> Option<String> {
    let xlsx = grouped_unions(&ooxml_of_typed(typed));
    // A union beside what is no reference keeps every `~` of the formula as it was typed, without
    // parentheses, which only a typed formula reads.
    let read = parse_as_loaded(&xlsx, Dialect::Ooxml, context).or_else(|unread| {
        let written = ooxml_of_typed(typed);
        if written.contains('~') {
            let closed = close_brackets(&written).unwrap_or(written);
            parse_typed(&closed, context)
        } else {
            Err(unread)
        }
    });
    if let Ok(expression) = read {
        return Some(match dialect {
            Dialect::Ooxml => print(&expression, dialect),
            Dialect::OpenFormula => format!("of:={}", print(&expression, dialect)),
        });
    }
    if typed.is_empty() || !can_be_kept_unread(typed, &ooxml_of_typed(typed)) {
        return None;
    }
    let unread = translate(&xlsx, Dialect::Ooxml, Dialect::Ooxml, context).ok()?;
    // A text that is read once written again, or that has no error, would show a value that the
    // office does not.
    if parse_as_loaded(&unread, Dialect::Ooxml, context).is_err() {
        unreadable_error(&unread, Dialect::Ooxml)?;
    }
    translate(&xlsx, Dialect::Ooxml, dialect, context).ok()
}

/// `xlsx` with each union of references (`A1~B2`) as XLSX writes it, `(A1,B2)`, each side being
/// a reference or an intersection of references. A `~` beside a call, a parenthesis, a number or
/// a boolean stays.
fn grouped_unions(xlsx: &str) -> String {
    let of_reference = |c: char| continues_name(c) || matches!(c, '$' | ':' | '!');
    // Where the reference that starts at `from` ends; `from` itself when none does.
    let end_of = |from: usize| {
        let mut quote = false;
        let end = xlsx[from..]
            .find(|c: char| {
                quote ^= c == '\'';
                !(quote || c == '\'' || of_reference(c))
            })
            .map_or(xlsx.len(), |at| from + at);
        let word = &xlsx[from..end];
        let value = word.eq_ignore_ascii_case("TRUE")
            || word.eq_ignore_ascii_case("FALSE")
            || (word.starts_with(|c: char| c.is_ascii_digit()) && !word.contains([':', '!']));
        // A name before a parenthesis is that of a function.
        if value || xlsx[end..].starts_with('(') {
            from
        } else {
            end
        }
    };
    let after_spaces = |from: usize| xlsx.len() - xlsx[from..].trim_start().len();
    // An intersection, references with spaces between them, goes before a union.
    let intersection_end = |mut end: usize| {
        loop {
            let start = after_spaces(end);
            let stop = end_of(start);
            if start == end || stop == start {
                return end;
            }
            end = stop;
        }
    };
    let mut out = String::with_capacity(xlsx.len());
    let mut at = 0;
    while let Some(first) = xlsx[at..].chars().next() {
        // Texts and the brackets of a table are copied as they are.
        let closing = match first {
            '"' => Some('"'),
            '[' => Some(']'),
            _ => None,
        };
        if let Some(closing) = closing {
            let end = xlsx[at + 1..]
                .find(closing)
                .map_or(xlsx.len(), |n| at + n + 2);
            out.push_str(&xlsx[at..end]);
            at = end;
            continue;
        }
        let end = end_of(at);
        if end == at {
            // A name of a function, or what is no part of a reference.
            let name = xlsx[at..]
                .find(|c: char| !of_reference(c))
                .unwrap_or(xlsx.len() - at);
            let taken = name.max(first.len_utf8());
            out.push_str(&xlsx[at..at + taken]);
            at += taken;
            continue;
        }
        let mut next = intersection_end(end);
        let mut references = vec![&xlsx[at..next]];
        loop {
            let mark = after_spaces(next);
            if !xlsx[mark..].starts_with('~') {
                break;
            }
            let start = after_spaces(mark + 1);
            let stop = end_of(start);
            if stop == start {
                break;
            }
            next = intersection_end(stop);
            references.push(&xlsx[start..next]);
        }
        // An intersection with a call or a parenthesis binds tighter than the union, which
        // then stays as typed.
        let after_call =
            xlsx[..at].ends_with(char::is_whitespace) && xlsx[..at].trim_end().ends_with(')');
        let before_call = xlsx[next..].starts_with(char::is_whitespace)
            && xlsx[next..]
                .trim_start()
                .starts_with(|c: char| c == '(' || c.is_alphabetic());
        if references.len() > 1 && !after_call && !before_call {
            out.push('(');
            let quoted: Vec<String> = references
                .iter()
                .map(|one| with_quoted_sheets(one))
                .collect();
            out.push_str(&quoted.join(","));
            out.push(')');
        } else {
            out.push_str(&xlsx[at..next]);
        }
        at = next;
    }
    out
}

/// `reference` with each sheet whose name starts with a digit between quotes, without which a
/// union is not read. A name that is already between quotes stays as it is.
fn with_quoted_sheets(reference: &str) -> String {
    let mut quoted = false;
    reference
        .split_inclusive(move |c: char| {
            quoted ^= c == '\'';
            !quoted && matches!(c, ' ' | ':' | '!')
        })
        .map(|part| match part.strip_suffix('!') {
            Some(sheet) if sheet.starts_with(|c: char| c.is_ascii_digit()) => {
                format!("'{sheet}'!")
            }
            _ => part.to_owned(),
        })
        .collect()
}

/// Whether `typed`, whose XLSX form is `xlsx` and cannot be read, has a form there that stands for
/// it: no union (`~`), no `!` that is left out of an intersection, no quote or bracket left open
/// and no separator at its end.
fn can_be_kept_unread(typed: &str, xlsx: &str) -> bool {
    let mut quote = None;
    let mut brackets = 0_i32;
    let mut code = String::with_capacity(xlsx.len());
    for c in xlsx.chars() {
        match quote {
            Some(open) if c == open => quote = None,
            Some(_) => {}
            None if c == '"' || c == '\'' => quote = Some(c),
            None => {
                brackets += i32::from(c == '[') - i32::from(c == ']');
                code.push(c);
            }
        }
    }
    // The sheets of the typed syntax are before a point: a `!` that is left in the XLSX form
    // without a sheet was typed.
    let marks = |text: &str| {
        text.match_indices('!')
            .filter(|(at, _)| !ends_an_error(&text[..*at]))
            .count()
    };
    let stray = marks(&code) > 0 && marks(typed) > 0;
    quote.is_none()
        && brackets == 0
        && !stray
        && !code.contains('~')
        && !typed.trim_end().ends_with([',', ';'])
}

/// Whether `written` is the text of an error up to its `!`.
fn ends_an_error(written: &str) -> bool {
    written
        .trim_end_matches(|c: char| c.is_ascii_alphanumeric() || c == '/')
        .ends_with('#')
}

/// Whether the `!` after `written` and before `rest` has an operand on each side, outside the
/// brackets of a table: the intersection of two references.
fn intersects(written: &str, rest: &str) -> bool {
    let outside_brackets = written.matches('[').count() == written.matches(']').count();
    let before = written
        .trim_end()
        .ends_with(|c: char| (c != '.' && continues_name(c)) || matches!(c, ')' | '\'' | ']'));
    let after = rest
        .trim_start()
        .starts_with(|c: char| c.is_alphanumeric() || matches!(c, '_' | '$' | '(' | '\''));
    outside_brackets && before && after
}

/// `typed` with its sheets before `!`, its arguments separated by `,` and a space for each `!` of
/// an intersection.
fn ooxml_of_typed(typed: &str) -> String {
    let is_cell = |rest: &str| {
        let rest = rest.strip_prefix('$').unwrap_or(rest);
        let letters = rest.chars().take_while(char::is_ascii_alphabetic).count();
        let after = &rest[letters..];
        let after = after.strip_prefix('$').unwrap_or(after);
        let digits = after.chars().take_while(char::is_ascii_digit).count();
        let cell = (1..=3).contains(&letters)
            && digits > 0
            && !after[digits..].starts_with(|c: char| c.is_alphanumeric() || c == '_' || c == '(');
        // Whole columns (`A:C`) and whole rows (`1:3`) name their sheet too.
        cell || rest.split_once(':').is_some_and(|(from, to)| {
            let from = from.strip_prefix('$').unwrap_or(from);
            let to = to.strip_prefix('$').unwrap_or(to);
            let columns = (1..=3).contains(&from.len())
                && from.chars().all(|c| c.is_ascii_alphabetic())
                && to.starts_with(|c: char| c.is_ascii_alphabetic());
            let rows = !from.is_empty()
                && from.chars().all(|c| c.is_ascii_digit())
                && to.starts_with(|c: char| c.is_ascii_digit());
            columns || rows
        })
    };
    let mut out = String::with_capacity(typed.len());
    let mut quote = None;
    // Where the name that may be that of a sheet starts in what was written.
    let mut name = None;
    // Inside the braces of an array `;` ends a row, as in XLSX.
    let mut braces = 0_u32;
    for (at, c) in typed.char_indices() {
        if let Some(open) = quote {
            out.push(c);
            if c == open {
                quote = None;
            }
            continue;
        }
        match c {
            '"' | '\'' => {
                quote = Some(c);
                if c == '\'' {
                    name.get_or_insert(out.len());
                }
                out.push(c);
            }
            '.' if name.is_some() && is_cell(&typed[at + 1..]) => {
                out.push('!');
                name = None;
            }
            '{' | '}' => {
                braces = if c == '{' {
                    braces + 1
                } else {
                    braces.saturating_sub(1)
                };
                out.push(c);
                name = None;
            }
            ';' if braces == 0 => {
                out.push(',');
                name = None;
            }
            '$' if name.is_none() => {
                // The `$` of an absolute sheet is not written before its name.
                let sheet = typed[at + 1..].find('.').is_some_and(|end| {
                    let found = &typed[at + 1..at + 1 + end];
                    (found.ends_with('\'')
                        || found.chars().all(|c| c.is_alphanumeric() || c == '_'))
                        && is_cell(&typed[at + 2 + end..])
                });
                if sheet {
                    name = Some(out.len());
                } else {
                    out.push(c);
                }
            }
            c if c.is_alphabetic() || c == '_' => {
                name.get_or_insert(out.len());
                out.push(c);
            }
            c if c.is_ascii_digit() => out.push(c),
            '!' if !ends_an_error(&out) && intersects(&out, &typed[at + 1..]) => {
                out.push(' ');
                name = None;
            }
            c => {
                if c != '.' {
                    name = None;
                }
                out.push(c);
            }
        }
    }
    out
}

/// Whether a replacement of `sheets` changes the result that a formula of the regions shows, so
/// that what the formula matched when the search began is not what the search finds there.
fn cascades(
    workbook: &Workbook,
    regions: &[(String, CellPos, CellPos)],
    sheets: &[SheetEdits],
) -> bool {
    let mut frontier: Vec<(usize, CellPos, CellPos)> = sheets
        .iter()
        .flat_map(|edited| {
            edited
                .edits
                .iter()
                .map(|(pos, _)| (edited.index, *pos, *pos))
        })
        .collect();
    let mut reached: HashSet<(usize, CellPos)> = HashSet::new();
    let mut session = sheetrs_calc::Session::new();
    while !frontier.is_empty() {
        let readers = session.formulas_that_read_any(workbook, &frontier);
        frontier = Vec::new();
        for (sheet, pos) in readers {
            if reached.insert((sheet, pos)) {
                frontier.push((sheet, pos, pos));
            }
        }
    }
    reached.iter().any(|(sheet, pos)| {
        regions.iter().any(|(name, first, last)| {
            workbook.find_sheet_position(name) == Some(*sheet)
                && (first.row..=last.row).contains(&pos.row)
                && (first.col..=last.col).contains(&pos.col)
        })
    })
}

/// Replaces the cells one at a time, in the order the oracle visits them, and calculates the
/// formulas that read each cell it changes before it looks at the next, as the office does with
/// automatic calculation on. A failure puts the workbook back as it was.
fn replace_cell_by_cell(
    workbook: &mut Workbook,
    regions: &[(String, CellPos, CellPos)],
    replacing: &Replacing<'_>,
    cells: &mut Vec<(usize, CellPos, CellPos)>,
) -> Result<usize, Error> {
    let backup = workbook.clone();
    let stale_before = stale_formulas(workbook);
    let mut session = sheetrs_calc::Session::new();
    let done = (|| {
        let mut visited: HashSet<(String, CellPos)> = HashSet::new();
        let mut changed = 0;
        for (sheet, first, last) in regions {
            let positions: Vec<CellPos> = workbook
                .sheet(sheet)
                .ok_or_else(|| Error::NoSuchSheet(sheet.clone()))?
                .cells_in(*first, *last)
                .map(|(pos, _)| pos)
                .collect();
            for pos in positions {
                if !visited.insert((sheet.clone(), pos)) {
                    continue;
                }
                let one = [(sheet.clone(), pos, pos)];
                let edits = collect(workbook, &one, replacing)?;
                let before = cells.len();
                changed += apply(workbook, edits, cells)?;
                if cells.len() > before {
                    recalculate_readers(workbook, &mut session, &cells[before..], replacing.now)?;
                }
            }
        }
        Ok(changed)
    })();
    match done {
        Ok(changed) => {
            // What was calculated on the way gave the next cell something to look at, with a
            // clock that is not the one of the calculation that follows; the formulas that were
            // waiting for a calculation wait for it again.
            for (sheet, pos) in stale_before {
                workbook.mark_formula_stale(sheet, pos)?;
            }
            Ok(changed)
        }
        Err(error) => {
            workbook.restore(backup);
            Err(error)
        }
    }
}

/// The formulas of the workbook that wait for a calculation.
fn stale_formulas(workbook: &Workbook) -> Vec<(usize, CellPos)> {
    workbook
        .sheets()
        .enumerate()
        .flat_map(|(index, view)| {
            view.cells_by_column()
                .filter(|(_, cell)| cell.formula.is_some() && cell.stale)
                .map(|(pos, _)| (index, pos))
                .collect::<Vec<_>>()
        })
        .collect()
}

/// Calculates the formulas that read `cells`, and those that read them in turn.
fn recalculate_readers(
    workbook: &mut Workbook,
    session: &mut sheetrs_calc::Session,
    cells: &[(usize, CellPos, CellPos)],
    now: f64,
) -> Result<(), Error> {
    let readers = session.formulas_that_read_any(workbook, cells);
    if readers.is_empty() {
        return Ok(());
    }
    for (sheet, pos) in readers {
        workbook.mark_formula_stale(sheet, pos)?;
    }
    let options = sheetrs_calc::Options {
        now: sheetrs_calc::Clock::Fixed(now),
        all: false,
    };
    session.recalculate(workbook, options)?;
    Ok(())
}

/// What a replacement looks for and writes, and the serial date it is made on.
struct Replacing<'a> {
    search: &'a Search,
    matcher: &'a Matcher,
    replacement: &'a str,
    now: f64,
}

/// The edits that the replacement makes, found without changing anything.
fn collect(
    workbook: &Workbook,
    regions: &[(String, CellPos, CellPos)],
    replacing: &Replacing<'_>,
) -> Result<Vec<SheetEdits>, Error> {
    let &Replacing {
        search,
        matcher,
        replacement,
        now,
    } = replacing;
    let dialect = dialect(workbook);
    let names: Vec<&str> = workbook
        .names()
        .iter()
        .map(|name| name.name.as_str())
        .collect();
    let sheet_refs: Vec<&str> = workbook.sheets().map(|view| view.name()).collect();
    let context = Context {
        names: &names,
        sheets: Some(&sheet_refs),
    };
    let mut seen: HashSet<(&str, CellPos)> = HashSet::new();
    let mut sheets: Vec<SheetEdits> = Vec::new();
    for (sheet, first, last) in regions {
        let index = workbook
            .find_sheet_position(sheet)
            .ok_or_else(|| Error::NoSuchSheet(sheet.clone()))?;
        let Some(view) = workbook.sheet(sheet) else {
            return Err(Error::NoSuchSheet(sheet.clone()));
        };
        let arrays = view.array_areas();
        let in_array = |pos: CellPos| {
            arrays.iter().any(|(a, b)| {
                (a.row..=b.row).contains(&pos.row) && (a.col..=b.col).contains(&pos.col)
            })
        };
        let mut reader = Reader::new(dialect, context);
        let mut edits: Vec<(CellPos, Edit)> = Vec::new();
        for (pos, cell) in view.cells_in(*first, *last) {
            if in_array(pos)
                || skips_row(&view, pos.row, search)
                || !seen.insert((sheet.as_str(), pos))
            {
                continue;
            }
            let has_formula = cell.formula.is_some();
            let Some(SearchedText { text, prefix }) = read_text(
                workbook,
                &mut reader,
                &view,
                (index, pos),
                &cell,
                search.look_in,
            )?
            else {
                continue;
            };
            let formula_text = search.look_in == SearchIn::Formulas && has_formula;
            if has_formula && !formula_text && cell.stale {
                return Err(Error::NotCalculated);
            }
            let Some(replaced) = matcher.replace(&text, replacement) else {
                continue;
            };
            let text_cell = !replaced.is_empty()
                && sheetrs_formula::is_text_code(workbook.number_format_of(index, pos));
            // What starts with `=` typed into a cell is a formula, when it can be read as one.
            let written = replaced
                .strip_prefix('=')
                .filter(|_| !formula_text && !text_cell)
                .and_then(|inner| typed_formula(inner, dialect, context));
            if let Some(formula) = written {
                edits.push((pos, Edit::Formula(formula)));
                continue;
            }
            // The office closes the parentheses that the new text of a formula leaves open.
            let closed = |text: &str| {
                sheetrs_formula::close_brackets(text).unwrap_or_else(|| text.to_owned())
            };
            let edit = match (prefix, replaced.strip_prefix('=')) {
                (Some(prefix), Some(inner)) if formula_text => {
                    Edit::Formula(format!("{prefix}{}", closed(inner)))
                }
                (None, _) if formula_text => Edit::Formula(closed(&replaced)),
                _ => constant(workbook, &replaced, (text_cell, has_formula), now),
            };
            edits.push((pos, edit));
        }
        if !edits.is_empty() {
            sheets.push(SheetEdits {
                index,
                has_groups: view.has_shared_groups(),
                edits,
            });
        }
    }
    Ok(sheets)
}
