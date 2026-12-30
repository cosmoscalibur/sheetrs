//! Core types of sheetrs.

mod cell_style;
mod conditional;
mod coord;
mod date;
mod digit;
mod digit_data;
mod external;
mod filter;
mod lines;
mod locale;
mod locale_data;
#[doc(hidden)]
pub mod markup;
mod name_comparison;
mod note;
mod opaque;
mod print;
mod settings;
mod store;
mod table;
mod validation;
mod workbook;

/// How many threads read a sheet of `cells` cells in the steps that split their work by formula: one
/// for a small sheet and for a target without threads, and two, the most that the project uses, for a
/// sheet with so many cells that the second thread pays for itself.
#[must_use]
pub fn threads_for(cells: usize) -> usize {
    /// The cells of a sheet from which a second thread is worth starting.
    const PARALLEL_CELLS: usize = 20_000;
    if cfg!(target_family = "wasm") || cells < PARALLEL_CELLS {
        1
    } else {
        std::thread::available_parallelism()
            .map_or(1, usize::from)
            .min(2)
    }
}

pub use cell_style::{CellProtection, CellStyle, Rgb};
pub use conditional::{
    ConditionOperator, ConditionalEntry, ConditionalFormat, ConditionalStyle, Threshold,
};
pub use coord::{
    AxisRef, CellPos, CellRef, MAX_COLS, MAX_ROWS, RefError, rule_span_after_insertion,
    span_after_deletion, span_after_insertion,
};
pub use digit::digit_twips;
pub use external::{
    CachedValue, ExternalCache, external_addresses, external_numbers, external_sheet, linked_sheet,
    linked_sheet_name,
};
pub use filter::{AutoFilter, FilterCondition, FilterOperator, keeps_hidden_buttons};
pub use lines::{LineAttrs, LineVisibility, Size};
pub use locale::{DateOrder, Locale, TypedKind, UnknownLocale};
pub use name_comparison::{is_same_name, push_comparison_letters, uppercase_name};
pub use note::CellNote;
pub use opaque::{
    Frame, OpaquePackage, OpaquePart, PackageFormat, Pristine, SheetOpaque, StyleRun, StyledCells,
};
pub use print::PrintSetup;
pub use settings::{
    CalculationMode, CellLineBreaks, Environment, Iteration, LabelLookup, LinkUpdate, Overrides,
    SearchMode, Settings,
};
pub use store::{
    AbsorbError, Block, CellView, DEFAULT_MAX_ARRAY_CELLS, EditError, FormulaRef, LimitError, Line,
    MAX_ARRAY_CELLS_CEILING, RowMajor, SharedMember, SheetBuilder, SheetView, ValueRef,
    max_array_cells, set_max_array_cells,
};
pub use table::Table;
pub use validation::{
    AlertStyle, ErrorAlert, InputMessage, ListDisplay, Validation, ValidationKind,
    ValidationOperator,
};
pub use workbook::{
    Cell, DateSystem, ErrorKind, ExternalLink, FileProperties, Formula, FormulaGrammar,
    MACRO_WARNING, MacroKind, MacroModule, NamedExpression, SecurityWarning, Value, Visibility,
    Workbook,
};
