//! Panic hook: keeps `console_error_panic_hook` behaviour and also remembers the
//! message so the JS wrapper can show it after the WASM instance traps.
//!
//! On `wasm32-unknown-unknown` a panic aborts and JS sees a `WebAssembly.RuntimeError`
//! with no useful message; `last_panic_message()` supplies it.

use std::cell::RefCell;
use wasm_bindgen::prelude::*;

thread_local! {
    static LAST_PANIC: RefCell<Option<String>> = const { RefCell::new(None) };
}

pub(crate) fn record_panic_message(message: String) {
    LAST_PANIC.with(|slot| *slot.borrow_mut() = Some(message));
}

/// Install the hook (idempotent in effect; later calls replace the hook).
pub(crate) fn install_panic_hook() {
    std::panic::set_hook(Box::new(|info| {
        record_panic_message(info.to_string());
        #[cfg(target_arch = "wasm32")]
        console_error_panic_hook::hook(info);
    }));
}

/// Message of the most recent Rust panic in this module instance, if any.
#[wasm_bindgen]
pub fn last_panic_message() -> Option<String> {
    LAST_PANIC.with(|slot| slot.borrow().clone())
}

/// Deliberately panic. Test hook for the JS recovery wrapper; never call from the UI.
#[wasm_bindgen]
pub fn debug_panic() {
    panic!("debug_panic: deliberate panic to test JS recovery");
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn records_last_panic_message() {
        record_panic_message("boom".to_string());
        assert_eq!(last_panic_message().as_deref(), Some("boom"));
    }
}
