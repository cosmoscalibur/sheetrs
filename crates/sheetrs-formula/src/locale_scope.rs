//! The locale of the calculation in progress, which the functions that read and show values follow.

use std::cell::{Cell, RefCell};
use std::sync::Arc;

use sheetrs_core::Locale;

use crate::collation_data::{ORDER_OF, ORDERS, Order};

thread_local! {
    static CURRENT: RefCell<Arc<Locale>> = RefCell::new(Arc::new(Locale::en_us()));
    static ORDER: Cell<&'static Order> = Cell::new(order_of(&Locale::en_us()));
}

/// The order of texts that a locale follows: the root order for a locale that has none of its own.
fn order_of(locale: &Locale) -> &'static Order {
    let at = ORDER_OF
        .iter()
        .find(|(language, country, _)| {
            language.eq_ignore_ascii_case(locale.language())
                && country.eq_ignore_ascii_case(locale.country())
        })
        .map_or(0, |(_, _, at)| *at);
    &ORDERS[at]
}

/// The order of texts of the locale of the calculation.
pub(crate) fn order() -> &'static Order {
    ORDER.with(Cell::get)
}

/// Makes `locale` the one the calculation on this thread follows.
pub(crate) fn use_locale(locale: &Arc<Locale>) {
    CURRENT.with(|current| {
        let same = Arc::ptr_eq(&current.borrow(), locale);
        if !same {
            *current.borrow_mut() = Arc::clone(locale);
            ORDER.with(|order| order.set(order_of(locale)));
        }
    });
}

/// The locale of this thread, to put back with [`use_locale`].
pub(crate) fn current() -> Arc<Locale> {
    CURRENT.with(|current| Arc::clone(&current.borrow()))
}

/// Runs `read` with the locale of the calculation.
pub(crate) fn with<T>(read: impl FnOnce(&Locale) -> T) -> T {
    CURRENT.with(|current| read(&current.borrow()))
}

/// `text` with the decimal point of a number written for the locale of the calculation.
pub(crate) fn localized(text: String) -> String {
    let decimal = with(Locale::decimal);
    if decimal == '.' {
        text
    } else {
        text.replace('.', &decimal.to_string())
    }
}
