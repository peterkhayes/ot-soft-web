//! Recover the VB6 `Rnd` state of a GLA Stochastic OT run from its FullHistory file, then
//! replay the run and report the first divergence (tasks/done/seeded-rng.md).
//!
//! Usage: gla_seed_recovery <input.txt> <FullHistory.txt> <cycles> <initial_plast> <final_plast>
//! Env: `ALL_STATES=1` searches all 2^24 states instead of the 65,536 a fresh-process
//! `Randomize` can produce; `STATE=<hex>` skips the search.
//!
//! The search matches only the Input column: which exemplar a trial picks depends on the
//! random draws alone (a fixed number of Gaussians, then one `Rnd`), not on ranking values, so
//! the seed is found even when the learning logic disagrees with VB6.

use ot_soft::vb6::rnd::{RANDOMIZE_CANDIDATES, VbRnd};
use ot_soft::{GlaOptions, GlaRunner};

/// Trials compared per candidate state during the search.
const PROBE_TRIALS: usize = 40;
/// FullHistory values are printed with 4 decimals.
const VALUE_TOLERANCE: f64 = 5e-5;

/// One FullHistory data row: input, generated and heard forms, then ranking values.
#[derive(Debug)]
struct Row {
    forms: [String; 3],
    values: Vec<f64>,
}

impl Row {
    fn matches(&self, other: &Row) -> bool {
        self.forms == other.forms
            && self.values.len() == other.values.len()
            && (self.values.iter().zip(&other.values))
                .all(|(a, b)| (a - b).abs() <= VALUE_TOLERANCE)
    }
}

/// Parse FullHistory data rows, skipping the header and "(Initial)" rows.
///
/// A row's forms and values are its last `3 + constraints` cells: Rust writes VB6
/// `RankingValueAdjustment`'s change columns at the start of a mismatched trial's line.
fn parse_rows(text: &str) -> Vec<Row> {
    let mut lines = text.lines();
    let header = lines.next().unwrap_or_default();
    let nc = header.split('\t').filter(|c| !c.trim().is_empty()).count() - 4;
    lines
        .filter(|l| !l.starts_with("(Initial)"))
        .map(|l| l.split('\t').map(str::trim).collect::<Vec<_>>())
        .filter(|cells| cells.len() >= nc + 4)
        .map(|cells| {
            let tail = &cells[cells.len() - nc - 3..];
            Row {
                forms: [0, 1, 2].map(|i| tail[i].to_string()),
                values: tail[3..]
                    .iter()
                    .map(|c| c.parse().expect("ranking value"))
                    .collect(),
            }
        })
        .collect()
}

/// Replay `trials` learning trials from `rnd` and return the FullHistory rows.
fn replay(input: &str, opts: &GlaOptions, rnd: VbRnd, trials: usize) -> Vec<Row> {
    let mut runner = GlaRunner::with_vb_rnd(input, opts, rnd).expect("runner");
    runner.run_chunk(trials).expect("run");
    parse_rows(runner.full_history_so_far().expect("full history enabled"))
}

fn inputs_match(rows: &[Row], expected: &[Row]) -> bool {
    rows.len() == expected.len()
        && rows
            .iter()
            .zip(expected)
            .all(|(a, b)| a.forms[0] == b.forms[0])
}

/// Candidate states, split across threads, whose replay picks the same inputs as `probe`.
fn search(input: &str, opts: &GlaOptions, candidates: &[VbRnd], probe: &[Row]) -> Vec<VbRnd> {
    let threads = std::thread::available_parallelism().map_or(1, |n| n.get());
    std::thread::scope(|s| {
        let handles: Vec<_> = candidates
            .chunks(candidates.len().div_ceil(threads))
            .map(|chunk| {
                s.spawn(move || {
                    chunk
                        .iter()
                        .copied()
                        .filter(|&r| inputs_match(&replay(input, opts, r, probe.len()), probe))
                        .collect::<Vec<_>>()
                })
            })
            .collect();
        handles
            .into_iter()
            .flat_map(|h| h.join().expect("search thread"))
            .collect()
    })
}

fn main() {
    let args: Vec<String> = std::env::args().collect();
    let [_, input_path, history_path, cycles, initial, final_] = &args[..] else {
        eprintln!(
            "usage: gla_seed_recovery <input> <FullHistory> <cycles> <initial_plast> <final_plast>"
        );
        std::process::exit(2);
    };
    let input = std::fs::read_to_string(input_path).expect("read input");
    let vb6_rows = parse_rows(&std::fs::read_to_string(history_path).expect("read history"));

    let mut opts = GlaOptions::new();
    opts.cycles = cycles.parse().expect("cycles");
    opts.initial_plasticity = initial.parse().expect("initial plasticity");
    opts.final_plasticity = final_.parse().expect("final plasticity");
    opts.generate_full_history = true;

    let states: Vec<VbRnd> = match std::env::var("STATE") {
        Ok(hex) => vec![VbRnd::from_state(
            u32::from_str_radix(hex.trim_start_matches("0x"), 16).expect("hex STATE"),
        )],
        Err(_) => {
            let candidates: Vec<VbRnd> = if std::env::var("ALL_STATES").is_ok() {
                (0..1u32 << 24).map(VbRnd::from_state).collect()
            } else {
                (0..RANDOMIZE_CANDIDATES)
                    .map(VbRnd::randomize_candidate)
                    .collect()
            };
            let probe = &vb6_rows[..PROBE_TRIALS.min(vb6_rows.len())];
            let found = search(&input, &opts, &candidates, probe);
            println!(
                "{} of {} states pick the first {} inputs",
                found.len(),
                candidates.len(),
                probe.len()
            );
            found
        }
    };

    for rnd in states {
        let rows = replay(&input, &opts, rnd, vb6_rows.len());
        match rows.iter().zip(&vb6_rows).position(|(r, v)| !r.matches(v)) {
            None if rows.len() == vb6_rows.len() => println!(
                "state {:#08x}: all {} trials replay exactly",
                rnd.state(),
                rows.len()
            ),
            None => println!(
                "state {:#08x}: rows match but counts differ ({} vs VB6 {})",
                rnd.state(),
                rows.len(),
                vb6_rows.len()
            ),
            Some(i) => println!(
                "state {:#08x}: diverges at trial {}\n  rust: {:?}\n  vb6:  {:?}",
                rnd.state(),
                i + 1,
                rows[i],
                vb6_rows[i]
            ),
        }
    }
}
