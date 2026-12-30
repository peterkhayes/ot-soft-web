//! Helpers that emulate VB6 runtime behavior (numeric parsing, rounding,
//! formatting), so the port can reproduce the original program's quirks.

pub mod num;
pub mod rnd;
pub mod sort;
pub mod text;
