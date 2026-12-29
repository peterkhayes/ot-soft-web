//! Support shared by the iterative learners (GLA, NHG, MaxEnt, FT runners):
//! learning schedules, exemplar selection, likelihood, Gaussian RNG, and the
//! chunked-runner contract.

pub mod exemplars;
pub mod initial_rankings;
pub mod likelihood;
pub mod rng;
pub mod runner;
pub mod schedule;
