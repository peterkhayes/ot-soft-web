//! VB6 `Rnd` / `Randomize` emulation.
//!
//! VB6's generator is a 24-bit linear congruential generator (MS KB 231847):
//! `x = (x * 1140671485 + 12820163) mod 2^24`, and `Rnd()` returns `x / 2^24` as a `Single`.
//! `Randomize` without an argument hashes the clock (`Timer`) into bits 8–23 of the state and
//! keeps the low byte, so a run that seeds once in a fresh process starts from one of
//! [`RANDOMIZE_CANDIDATES`] states (see [`VbRnd::randomize_candidate`]).

/// LCG multiplier (`0x43FD43FD`).
const MULTIPLIER: u32 = 1_140_671_485;
/// LCG increment (`0xC39EC3`).
const INCREMENT: u32 = 12_820_163;
/// The state is 24 bits.
const STATE_MASK: u32 = 0x00FF_FFFF;
/// `2^24`, the number of distinct `Rnd()` values.
const STATE_RANGE: f32 = 16_777_216.0;
/// State of a fresh VB6 process before any `Randomize`.
pub const FRESH_PROCESS_STATE: u32 = 0x05_0000;
/// Bits that `Randomize` keeps; it overwrites bits 8–23.
const RANDOMIZE_KEEP_MASK: u32 = 0xFF00_00FF;
/// Number of states `Randomize` can produce from a given prior state (16 bits).
pub const RANDOMIZE_CANDIDATES: u32 = 1 << 16;

/// VB6's `Rnd` generator state.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct VbRnd {
    state: u32,
}

impl Default for VbRnd {
    fn default() -> Self {
        Self::fresh_process()
    }
}

impl VbRnd {
    /// The generator as a freshly started VB6 process has it.
    pub fn fresh_process() -> Self {
        VbRnd {
            state: FRESH_PROCESS_STATE,
        }
    }

    /// A generator with the given raw state (masked to 24 bits).
    pub fn from_state(state: u32) -> Self {
        VbRnd {
            state: state & STATE_MASK,
        }
    }

    /// The raw 24-bit state.
    pub fn state(&self) -> u32 {
        self.state
    }

    /// VB6 `Randomize seed`: hashes the high 32 bits of `seed` as a Double into bits 8–23.
    pub fn randomize(&mut self, seed: f64) {
        let high = (seed.to_bits() >> 32) as u32;
        self.set_randomize_bits((high & 0xFFFF) ^ (high >> 16));
    }

    /// The state after `Randomize` (any seed) in a fresh process, indexed by the 16 hashed bits
    /// (`0..RANDOMIZE_CANDIDATES`). Seed recovery searches these.
    pub fn randomize_candidate(hashed: u32) -> Self {
        let mut rnd = Self::fresh_process();
        rnd.set_randomize_bits(hashed);
        rnd
    }

    fn set_randomize_bits(&mut self, hashed: u32) {
        let bits = (hashed & 0xFFFF) << 8;
        self.state = ((self.state & RANDOMIZE_KEEP_MASK) | bits) & STATE_MASK;
    }

    /// VB6 `Rnd()`: advance and return the new state over `2^24` (exact as a `Single`, < 1).
    pub fn rnd(&mut self) -> f32 {
        self.state = self.state.wrapping_mul(MULTIPLIER).wrapping_add(INCREMENT) & STATE_MASK;
        self.state as f32 / STATE_RANGE
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn fresh_process_matches_vb6_sequence() {
        // VB6 `Debug.Print Rnd` x5 in a new process (no Randomize).
        let mut rnd = VbRnd::fresh_process();
        let got: Vec<f32> = (0..5).map(|_| rnd.rnd()).collect();
        let expected = [0.705_547_5, 0.533_424, 0.579_518_6, 0.289_562_5, 0.301_948];
        for (g, e) in got.iter().zip(expected) {
            assert!((g - e).abs() < 1e-6, "{got:?}");
        }
    }

    #[test]
    fn randomize_only_rewrites_bits_8_to_23() {
        let mut rnd = VbRnd::from_state(0xAB_CDEF);
        rnd.randomize(12345.678);
        assert_eq!(rnd.state() & 0xFF, 0xEF);
        let high = (12345.678f64.to_bits() >> 32) as u32;
        assert_eq!(rnd.state() >> 8, (high & 0xFFFF) ^ (high >> 16));
        let mut fresh = VbRnd::fresh_process();
        fresh.randomize(12345.678);
        assert_eq!(fresh, VbRnd::randomize_candidate(rnd.state() >> 8));
    }
}
