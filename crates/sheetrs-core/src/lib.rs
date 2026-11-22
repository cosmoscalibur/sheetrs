//! Core types of sheetrs.

mod coord;
mod date;
mod lines;
mod locale;
mod locale_data;
mod opaque;
mod settings;
mod store;
mod workbook;

pub use coord::{AxisRef, CellPos, CellRef, MAX_COLS, MAX_ROWS, RefError};
pub use lines::{LineAttrs, LineVisibility, Size};
pub use locale::{DateOrder, Locale, UnknownLocale};
pub use opaque::{
    Frame, OpaquePackage, OpaquePart, PackageFormat, Pristine, SheetOpaque, StyleRun, StyledCells,
};
pub use settings::{Environment, Iteration, Overrides, SearchMode, Settings};
pub use store::{
    AbsorbError, Block, CellView, EditError, FormulaRef, LimitError, Line, MAX_ARRAY_CELLS,
    RowMajor, SharedMember, SheetBuilder, SheetView, ValueRef,
};
pub use workbook::{
    Cell, DateSystem, ErrorKind, ExternalLink, Formula, FormulaGrammar, MacroKind, MacroModule,
    NamedExpression, Value, Visibility, Workbook,
};
