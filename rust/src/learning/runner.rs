//! Contract shared by the chunked (resumable) runners for GLA, NHG, MaxEnt and FT.

/// Trait documenting the chunked runner contract.
/// Not exported via wasm_bindgen, but mirrored by a TypeScript interface.
/// Implemented by each algorithm's runner struct for consistency.
#[allow(dead_code)]
pub(crate) trait ChunkedRunner {
    /// Advance up to `max_work` units of work. Returns true when done; fails where the VB6
    /// original crashes (see `error.rs`).
    fn run_chunk(&mut self, max_work: usize) -> Result<bool, crate::error::OtError>;
    /// Progress as [completed, total].
    fn progress(&self) -> [f64; 2];
}
