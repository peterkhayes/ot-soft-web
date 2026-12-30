//! Shared Gaussian RNG for stochastic learners (GLA, NHG).
//!
//! Box-Muller transform matching the VB6 `Gaussian()` function, over VB6's own `Rnd`
//! generator ([`VbRnd`]), so a run seeded with a VB6 run's state replays it.

use crate::vb6::rnd::VbRnd;
use chrono::Timelike;

/// VB6 `Randomize` with no argument in a fresh process: seeds from `Timer`.
fn randomized_vb_rnd() -> VbRnd {
    let mut rnd = VbRnd::fresh_process();
    rnd.randomize(timer(chrono::Local::now().time()));
    rnd
}

/// VB6 `Timer`: seconds since local midnight, as a `Single`.
fn timer(now: chrono::NaiveTime) -> f64 {
    let seconds =
        f64::from(now.num_seconds_from_midnight()) + f64::from(now.nanosecond()) / 1_000_000_000.0;
    f64::from(seconds as f32)
}

/// Controls how `gaussian()` maps its output.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum GaussianMode {
    /// Standard normal: values span (−∞, +∞).
    Standard,
    /// Demi-Gaussian (half-normal): returns `abs(value)`, always ≥ 0.
    /// Used by NHG when the "positive demi-Gaussians" option is enabled.
    DemiGaussian,
}

/// Gaussian RNG state. Caches the second value from Box-Muller.
pub struct Rng {
    rnd: VbRnd,
    stored: Option<f64>,
    mode: GaussianMode,
    /// Test hook: scripted standard-normal values returned (in order) before
    /// falling back to the real generator.
    #[cfg(test)]
    scripted: std::collections::VecDeque<f64>,
    /// Test hook: number of `gaussian()` calls made.
    #[cfg(test)]
    pub gaussian_calls: usize,
}

impl Rng {
    /// Create a new RNG with the given Gaussian mode, seeded like VB6 `Randomize` (clock).
    pub fn new(mode: GaussianMode) -> Self {
        Self::from_vb_rnd(mode, randomized_vb_rnd())
    }

    /// Create a new RNG drawing from the given VB6 generator state (replay).
    pub fn from_vb_rnd(mode: GaussianMode, rnd: VbRnd) -> Self {
        Rng {
            rnd,
            stored: None,
            mode,
            #[cfg(test)]
            scripted: Default::default(),
            #[cfg(test)]
            gaussian_calls: 0,
        }
    }

    /// Test hook: queue values that the next `gaussian()` calls will return.
    #[cfg(test)]
    pub fn script_gaussians(&mut self, values: &[f64]) {
        self.scripted.extend(values.iter().copied());
    }

    /// VB6 `Rnd()`: uniform in [0, 1) on VB6's 24-bit grid (multiples of 2^-24), exact as a
    /// `Single` and never 1.0.
    pub fn uniform(&mut self) -> f64 {
        f64::from(self.rnd.rnd())
    }

    /// Standard normal deviate (σ=1). Scale by noise_sigma at call site.
    ///
    /// In `DemiGaussian` mode, returns `abs(value)`.
    pub fn gaussian(&mut self) -> f64 {
        #[cfg(test)]
        {
            self.gaussian_calls += 1;
            if let Some(v) = self.scripted.pop_front() {
                return v;
            }
        }
        let val = if let Some(stored) = self.stored.take() {
            stored
        } else {
            loop {
                // `2 * Rnd - 1` is exact in Single, so f64 here matches VB6.
                let v1 = 2.0 * self.uniform() - 1.0;
                let v2 = 2.0 * self.uniform() - 1.0;
                let r = v1 * v1 + v2 * v2;
                if r > 0.0 && r < 1.0 {
                    let fac = (-2.0 * r.ln() / r).sqrt();
                    self.stored = Some(v1 * fac);
                    break v2 * fac;
                }
            }
        };
        match self.mode {
            GaussianMode::Standard => val,
            GaussianMode::DemiGaussian => val.abs(),
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn timer_is_seconds_since_midnight_as_single() {
        let time = chrono::NaiveTime::from_hms_milli_opt(13, 45, 30, 250).unwrap();
        assert_eq!(timer(time), 49_530.25);
    }

    #[test]
    fn uniform_follows_vb_rnd() {
        let mut rng = Rng::from_vb_rnd(GaussianMode::Standard, VbRnd::fresh_process());
        let mut rnd = VbRnd::fresh_process();
        for _ in 0..10 {
            assert_eq!(rng.uniform(), f64::from(rnd.rnd()));
        }
    }
}
