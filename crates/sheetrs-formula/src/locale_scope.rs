//! The locale of the calculation in progress, which the functions that read and show values follow.

use std::cell::RefCell;
use std::sync::Arc;

use sheetrs_core::Locale;

thread_local! {
    static CURRENT: RefCell<Arc<Locale>> = RefCell::new(Arc::new(Locale::en_us()));
}

/// Makes `locale` the one the calculation on this thread follows.
pub(crate) fn use_locale(locale: &Arc<Locale>) {
    CURRENT.with(|current| {
        let same = Arc::ptr_eq(&current.borrow(), locale);
        if !same {
            *current.borrow_mut() = Arc::clone(locale);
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
