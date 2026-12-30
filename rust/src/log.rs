//! Stateful logger: `ot_log!` writes to the browser console (WASM) or stderr
//! (native) and appends to a thread-local buffer exposed via `get_log()`.

use std::cell::{Cell, RefCell};
use wasm_bindgen::prelude::*;

thread_local! {
    static LOG_BUFFER: RefCell<Vec<String>> = const { RefCell::new(Vec::new()) };
    static SUPPRESSED: Cell<bool> = const { Cell::new(false) };
}

pub(crate) fn log_buffer_push(msg: String) {
    if SUPPRESSED.with(Cell::get) {
        return;
    }
    LOG_BUFFER.with(|buf| buf.borrow_mut().push(msg));
}

/// Run `f` with `ot_log!` output captured nowhere (not buffered, not echoed).
/// Used for helper reruns (necessity, mass deletion) that VB6 does not write to the
/// "HowIRanked" file.
pub(crate) fn suppressed<T>(f: impl FnOnce() -> T) -> T {
    let was = SUPPRESSED.with(|s| s.replace(true));
    let out = f();
    SUPPRESSED.with(|s| s.set(was));
    out
}

/// False while inside [`suppressed`].
pub(crate) fn is_enabled() -> bool {
    !SUPPRESSED.with(Cell::get)
}

/// Clear the log buffer. Call before an algorithm run to start fresh.
#[wasm_bindgen]
pub fn clear_log() {
    LOG_BUFFER.with(|buf| buf.borrow_mut().clear());
}

/// Retrieve the captured log, every line ending in a newline (as VB6 `Print #` writes the
/// HowIRanked file).
#[wasm_bindgen]
pub fn get_log() -> String {
    LOG_BUFFER.with(|buf| buf.borrow().iter().map(|l| format!("{l}\n")).collect())
}

/// Log a message to the browser console (WASM) or stderr (native),
/// and capture it in the log buffer for later retrieval via `get_log()`.
#[macro_export]
macro_rules! ot_log {
    ($($arg:tt)*) => {
        {
            if $crate::log::is_enabled() {
            let msg = format!($($arg)*);
            $crate::log::log_buffer_push(msg.clone());
            #[cfg(target_arch = "wasm32")]
            {
                use wasm_bindgen::prelude::*;
                #[wasm_bindgen]
                extern "C" {
                    #[wasm_bindgen(js_namespace = console)]
                    fn log(s: &str);
                }
                log(&msg);
            }
            #[cfg(not(target_arch = "wasm32"))]
            {
                eprintln!("{}", msg);
            }
            }
        }
    };
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn test_log_buffer_capture_and_clear() {
        clear_log();
        ot_log!("hello {}", 42);
        ot_log!("world");
        assert_eq!(get_log(), "hello 42\nworld\n");
        clear_log();
        assert_eq!(get_log(), "");
    }
}
