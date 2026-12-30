//! Random tableaux that look like analyses: most have a hidden ranking that makes the winners
//! win. Seeded, so the same seed always gives the same tableaux.

use crate::case::{Candidate, Content, Form};
use ot_soft::is_faithfulness_name;

/// SplitMix64: small, and unlike library generators it will never change under us.
pub struct Random(u64);

impl Random {
    pub fn new(seed: u64) -> Self {
        Random(seed)
    }

    fn next(&mut self) -> u64 {
        self.0 = self.0.wrapping_add(0x9E37_79B9_7F4A_7C15);
        let mut z = self.0;
        z = (z ^ (z >> 30)).wrapping_mul(0xBF58_476D_1CE4_E5B9);
        z = (z ^ (z >> 27)).wrapping_mul(0x94D0_49BB_1331_11EB);
        z ^ (z >> 31)
    }

    /// An integer in `low..=high`.
    fn range(&mut self, low: usize, high: usize) -> usize {
        low + (self.next() % (high - low + 1) as u64) as usize
    }

    fn percent(&mut self, chance: usize) -> bool {
        self.range(1, 100) <= chance
    }

    fn shuffle<T>(&mut self, items: &mut [T]) {
        for i in (1..items.len()).rev() {
            items.swap(i, self.range(0, i));
        }
    }
}

/// Percent chance that a candidate of a `Variable` form is as frequent as the winner.
const TIE_CHANCE: usize = 25;

const MARKEDNESS: [&str; 6] = ["*Coda", "Onset", "*Complex", "*Voice", "*Hiatus", "Align"];
const FAITHFULNESS: [&str; 6] = [
    "Max",
    "Dep",
    "Ident(voice)",
    "Max(V)",
    "Dep(V)",
    "Ident(place)",
];

/// How the winners of a tableau are chosen.
#[derive(Clone, Copy)]
enum Winners {
    /// The best candidate under a hidden total ranking.
    Ranked,
    /// As `Ranked`, except in one form, where any candidate can win.
    OneWrong,
    /// Several attested candidates per form.
    Variable,
}

pub fn tableau(random: &mut Random) -> Content {
    let markedness = random.range(1, 3);
    let faithfulness = random.range(1, 3);
    let mut names: Vec<&str> = Vec::new();
    for (pool, count) in [(MARKEDNESS, markedness), (FAITHFULNESS, faithfulness)] {
        let mut pool = pool.to_vec();
        random.shuffle(&mut pool);
        names.extend(&pool[..count]);
    }
    if random.percent(20) {
        random.shuffle(&mut names);
    }
    let mut ranking: Vec<usize> = (0..names.len()).collect();
    random.shuffle(&mut ranking);

    let winners = match random.range(1, 10) {
        1..=7 => Winners::Ranked,
        8..=9 => Winners::OneWrong,
        _ => Winners::Variable,
    };
    let form_count = random.range(1, 5);
    let wrong_form = random.range(0, form_count - 1);
    let forms = (0..form_count)
        .map(|f| form(random, f, &names, &ranking, winners, f == wrong_form))
        .collect();
    Content {
        constraints: names.iter().map(|n| n.to_string()).collect(),
        forms,
    }
}

fn form(
    random: &mut Random,
    index: usize,
    names: &[&str],
    ranking: &[usize],
    winners: Winners,
    is_wrong_form: bool,
) -> Form {
    let mut candidates: Vec<Candidate> = Vec::new();
    for c in 0..random.range(2, 5) {
        let mut cells = candidate_violations(random, names, c == 0);
        // Identical candidates are rare in real files, so usually try again.
        for _ in 0..DUPLICATE_REROLLS {
            if candidates.iter().all(|other| other.violations != cells) {
                break;
            }
            cells = candidate_violations(random, names, c == 0);
        }
        candidates.push(Candidate {
            name: format!("out{}{}", index + 1, (b'a' + c as u8) as char),
            frequency: "0".to_string(),
            violations: cells,
        });
    }
    let harmony = |c: &Candidate| ranking.iter().map(|&r| c.violations[r]).collect::<Vec<_>>();
    let best = (0..candidates.len())
        .min_by_key(|&i| harmony(&candidates[i]))
        .expect("forms have candidates");
    match winners {
        Winners::OneWrong if is_wrong_form => {
            let any = random.range(0, candidates.len() - 1);
            candidates[any].frequency = "1".to_string();
        }
        Winners::Ranked | Winners::OneWrong => candidates[best].frequency = "1".to_string(),
        Winners::Variable => {
            for candidate in &mut candidates {
                let tied = random.percent(TIE_CHANCE);
                let frequency = if tied { 10 } else { random.range(0, 9) };
                candidate.frequency = frequency.to_string();
            }
            candidates[best].frequency = "10".to_string();
        }
    }
    Form {
        input: format!("in{}", index + 1),
        candidates,
    }
}

/// Attempts to avoid a candidate that repeats another's violations.
const DUPLICATE_REROLLS: usize = 3;

/// Violations of one candidate. As in real analyses, the faithful candidate has only Markedness
/// violations and the others pay in Faithfulness, which is what makes constraints conflict.
fn candidate_violations(random: &mut Random, names: &[&str], faithful: bool) -> Vec<i32> {
    let mut cells: Vec<i32> = (names.iter())
        .map(|name| {
            let is_faithfulness = is_faithfulness_name(name);
            if faithful && is_faithfulness {
                return 0;
            }
            let chance = if faithful || is_faithfulness { 55 } else { 30 };
            violations(random, chance)
        })
        .collect();
    // One violation at least of the kind this candidate is supposed to have, usually.
    let expected: Vec<usize> = (0..names.len())
        .filter(|&c| is_faithfulness_name(names[c]) != faithful)
        .collect();
    if expected.iter().all(|&c| cells[c] == 0) && random.percent(90) {
        cells[expected[random.range(0, expected.len() - 1)]] = 1;
    }
    cells
}

/// Nonzero with the given percent chance, and then usually 1.
fn violations(random: &mut Random, chance: usize) -> i32 {
    if !random.percent(chance) {
        return 0;
    }
    match random.range(1, 10) {
        1..=7 => 1,
        8..=9 => 2,
        _ => 3,
    }
}
