//! Stateful logger: `ot_log!` writes to the browser console (WASM) or stderr
//! (native) and appends to a thread-local buffer exposed via `get_log()`.

use std::cell::RefCell;
use wasm_bindgen::prelude::*;

thread_local! {
    static LOG_BUFFER: RefCell<Vec<String>> = const { RefCell::new(Vec::new()) };
}

pub(crate) fn log_buffer_push(msg: String) {
    LOG_BUFFER.with(|buf| buf.borrow_mut().push(msg));
}

/// Clear the log buffer. Call before an algorithm run to start fresh.
#[wasm_bindgen]
pub fn clear_log() {
    LOG_BUFFER.with(|buf| buf.borrow_mut().clear());
}

/// Retrieve the captured log as a newline-separated string.
#[wasm_bindgen]
pub fn get_log() -> String {
    LOG_BUFFER.with(|buf| buf.borrow().join("\n"))
}

/// Log a message to the browser console (WASM) or stderr (native),
/// and capture it in the log buffer for later retrieval via `get_log()`.
#[macro_export]
macro_rules! ot_log {
    ($($arg:tt)*) => {
        {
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
        assert_eq!(get_log(), "hello 42\nworld");
        clear_log();
        assert_eq!(get_log(), "");
    }
}
