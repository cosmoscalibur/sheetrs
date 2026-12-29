//! The flow of the production books, which every example that runs it shares.

use super::production_flow::Flow;

/// The headers and the sheets of the books that the flow prepares.
pub const PRODUCTION: Flow<'static> = Flow {
    table: "INPUTS",
    header_row: 0,
    key_header: "Code",
    filter_header: "Resumen Contadia",
    hidden_text: "1",
    columns_kept: 5,
    other_sheets: &[
        "INFO_PERSONAL",
        "AYUDA_MAPEADA",
        "BIENES",
        "DEUDAS",
        "INGRESOS",
        "RENTAS_LIQUIDAS",
    ],
};
