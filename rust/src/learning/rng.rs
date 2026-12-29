//! Shared Gaussian RNG for stochastic learners (GLA, NHG).
//!
//! Box-Muller transform matching the VB6 `Gaussian()` function.
//! Uses `getrandom` for a WASM-compatible (js) and native-compatible uniform source.

/// Number of distinct values VB6 `Rnd()` produces (its LCG state is 24 bits).
const VB6_RND_STEPS: f64 = 16_777_216.0;

/// Uniform sample in [0, 1) from a cryptographic source.
///
/// Uses the top 53 bits, so the result is exact and strictly below 1.0 (dividing all 64 bits
/// by 2^64 can round up to 1.0).
pub fn getrandom_uniform() -> f64 {
    let mut bytes = [0u8; 8];
    getrandom::getrandom(&mut bytes).expect("getrandom failed");
    let n = u64::from_le_bytes(bytes) >> 11;
    (n as f64) / 9_007_199_254_740_992.0 // 2^53
}

/// Map a uniform `u` in [0, 1) onto VB6 `Rnd()`'s grid of multiples of 2^-24.
fn to_vb6_rnd_grid(u: f64) -> f64 {
    (u * VB6_RND_STEPS).floor() / VB6_RND_STEPS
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
    /// Create a new RNG with the given Gaussian mode.
    pub fn new(mode: GaussianMode) -> Self {
        Rng {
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

    /// VB6 `Rnd()`: uniform in [0, 1) on VB6's 24-bit grid (multiples of 2^-24), so the
    /// value is exact as a `Single` and never reaches 1.0. (Rounding an f64 draw to `Single`
    /// instead can give exactly 1.0, which VB6 never returns; see the GLA MaxEnt sampler.)
    /// The sequence itself is not VB6's LCG yet (seeded-rng).
    pub fn uniform(&mut self) -> f64 {
        to_vb6_rnd_grid(getrandom_uniform())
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
                let v1 = 2.0 * getrandom_uniform() - 1.0;
                let v2 = 2.0 * getrandom_uniform() - 1.0;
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
    fn vb6_rnd_grid_stays_below_one_and_is_exact_as_single() {
        // The largest f64 below 1.0 must not round up to 1.0 (which VB6 Rnd never returns).
        let top = to_vb6_rnd_grid(1.0 - f64::EPSILON / 2.0);
        assert_eq!(top, 1.0 - 1.0 / VB6_RND_STEPS);
        assert_eq!(f64::from(top as f32), top);
        assert_eq!(to_vb6_rnd_grid(0.0), 0.0);
        for _ in 0..1000 {
            let u = getrandom_uniform();
            assert!((0.0..1.0).contains(&u));
        }
    }
}
