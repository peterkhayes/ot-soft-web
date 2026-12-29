//! Contract shared by the chunked (resumable) runners for GLA, NHG, MaxEnt and FT.

use crate::error::OtError;

/// Trait documenting the chunked runner contract.
/// Not exported via wasm_bindgen, but mirrored by a TypeScript interface.
/// Implemented by each algorithm's runner struct for consistency.
#[allow(dead_code)]
pub(crate) trait ChunkedRunner {
    /// Advance up to `max_work` units of work. Returns `Ok(true)` when done.
    /// Fails when the run reaches a path where VB6 crashes or hits `Stop`
    /// (the runner must not be used afterwards).
    fn run_chunk(&mut self, max_work: usize) -> Result<bool, OtError>;
    /// Progress as [completed, total].
    fn progress(&self) -> [f64; 2];
}
