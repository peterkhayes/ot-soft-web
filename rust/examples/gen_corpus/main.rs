//! Generate the synthetic conformance inputs and their manifests.
//!
//! - `corpus [--check]`: write `examples/synthetic/` and `conformance/manifest.synthetic.json`
//!   (`--check`: only verify that they are up to date). Run as `make corpus`.
//! - `sweep <seed> <count>`: write that many random tableaux and a manifest to
//!   `conformance/sweep/`, which is not committed. Run as `make corpus-sweep`.
//!
//! The committed corpus is the hand-written fixtures plus a regression set: the fewest random
//! tableaux (chosen greedily) that show every feature a large random sample shows.

mod case;
mod features;
mod fixtures;
mod random;

use case::{
    APRIORI_SUFFIX, Algorithm, Content, Fixture, Layout, Run, SCHEDULE_SUFFIX, input_path,
    manifest_cases,
};
use features::{Feature, SWEEP_ALGORITHMS};
use serde_json::{Value, json};
use std::collections::{BTreeMap, BTreeSet};
use std::fs;
use std::path::{Path, PathBuf};
use std::process::ExitCode;

const CORPUS: Layout = Layout {
    inputs: "examples/synthetic",
    golden: "conformance/golden/synthetic",
    id_prefix: "synthetic",
};
const CORPUS_MANIFEST: &str = "conformance/manifest.synthetic.json";

/// Not committed (see `.gitignore`).
const SWEEP_DIR: &str = "conformance/sweep";
const SWEEP: Layout = Layout {
    inputs: "conformance/sweep/inputs",
    golden: "conformance/sweep/golden",
    id_prefix: "sweep",
};
const SWEEP_MANIFEST: &str = "conformance/sweep/manifest.json";

/// The random sample the regression set is chosen from. Changing either changes the set, and
/// then its goldens must be collected again.
const REGRESSION_SEED: u64 = 1;
const REGRESSION_SAMPLE: usize = 1000;

/// Files by path relative to the repo root.
type Files = BTreeMap<String, Vec<u8>>;

fn repo_root() -> PathBuf {
    Path::new(env!("CARGO_MANIFEST_DIR"))
        .parent()
        .expect("rust/ is inside the repo")
        .to_path_buf()
}

/// Every file of a corpus: inputs, a priori tables, schedules and the manifest.
fn corpus_files(layout: &Layout, manifest: &str, description: &str, fixtures: &[Fixture]) -> Files {
    let cases: Vec<Value> = fixtures
        .iter()
        .flat_map(|f| manifest_cases(layout, f))
        .collect();
    let unique = |values: Vec<&str>, what: &str| {
        let set: BTreeSet<String> = values.iter().map(|v| v.to_lowercase()).collect();
        assert_eq!(set.len(), values.len(), "repeated {what}");
    };
    // Windows file names ignore case.
    unique(
        fixtures.iter().map(|f| f.name.as_str()).collect(),
        "fixture name",
    );
    unique(
        cases.iter().filter_map(|c| c["id"].as_str()).collect(),
        "case id",
    );

    let inputs = fixtures.iter().flat_map(|f| {
        [
            (input_path(layout, f, ""), Some(&f.input)),
            (input_path(layout, f, APRIORI_SUFFIX), f.apriori.as_ref()),
            (input_path(layout, f, SCHEDULE_SUFFIX), f.schedule.as_ref()),
        ]
        .into_iter()
        .filter_map(|(path, bytes)| Some((path, bytes?.clone())))
    });
    let manifest_text =
        serde_json::to_string_pretty(&json!({"description": description, "cases": cases}))
            .expect("manifest serializes");
    inputs
        .chain([(
            manifest.to_string(),
            format!("{manifest_text}\n").into_bytes(),
        )])
        .collect()
}

fn random_tableaux(seed: u64, count: usize) -> Vec<Content> {
    let mut random = random::Random::new(seed);
    (0..count).map(|_| random::tableau(&mut random)).collect()
}

/// Greedy set cover: repeatedly take the tableau showing the most features not yet seen. Each
/// is paired with the features it was taken for.
fn covering_set(tableaux: &[Content]) -> Vec<(&Content, BTreeSet<Feature>)> {
    let shown: Vec<BTreeSet<Feature>> = tableaux.iter().map(features::features).collect();
    let mut missing: BTreeSet<Feature> = shown.iter().flatten().cloned().collect();
    let mut chosen = Vec::new();
    while !missing.is_empty() {
        let gain = |i: &usize| shown[*i].intersection(&missing).count();
        // The first of equals, so the choice is stable.
        let best = (0..tableaux.len())
            .rev()
            .max_by_key(gain)
            .expect("a missing feature came from some tableau");
        let new: BTreeSet<Feature> = shown[best].intersection(&missing).cloned().collect();
        missing.retain(|f| !new.contains(f));
        chosen.push((&tableaux[best], new));
    }
    chosen
}

/// The error a run ends with in Rust, if any, as VB6 would show it.
fn expected_failure(run: Run, shown: &BTreeSet<Feature>) -> Run {
    let error = shown
        .iter()
        .find_map(|(a, name)| (*a == run.algorithm).then(|| name.strip_prefix("error "))?);
    match error {
        None => run,
        Some("maxent_zero_expected_violations") => {
            run.fails("dialog", "maxent_zero_expected_violations")
        }
        Some("minimal_pairs_overflow") => run.fails("runtime_error", "minimal_pairs_overflow"),
        Some(other) => panic!("random tableaux are not expected to give {other}"),
    }
}

fn random_fixture(name: String, content: &Content, covers: &str, runs: Vec<Run>) -> Fixture {
    let shown = features::features(content);
    let runs = (runs.into_iter())
        .map(|run| expected_failure(run, &shown))
        .collect();
    Fixture::new(&name, covers, content, runs)
}

/// The committed random tableaux, each run only through the algorithms it was chosen for.
fn regression_set() -> Vec<Fixture> {
    let sample = random_tableaux(REGRESSION_SEED, REGRESSION_SAMPLE);
    covering_set(&sample)
        .into_iter()
        .enumerate()
        .map(|(i, (content, new))| {
            let algorithms: BTreeSet<Algorithm> = new.iter().map(|(a, _)| *a).collect();
            let covers: Vec<String> = new
                .iter()
                .map(|(a, name)| format!("{}: {name}", a.id()))
                .collect();
            random_fixture(
                format!("Random{:02}", i + 1),
                content,
                &format!("Random tableau; {}", covers.join("; ")),
                algorithms.into_iter().map(Run::new).collect(),
            )
        })
        .collect()
}

fn committed_corpus() -> Files {
    let mut fixtures = fixtures::all();
    fixtures.extend(regression_set());
    corpus_files(
        &CORPUS,
        CORPUS_MANIFEST,
        "Conformance cases on synthetic inputs. Generated by `make corpus`; do not edit. \
         Inputs from Bruce Hayes or published research are in manifest.real.json.",
        &fixtures,
    )
}

fn write_files(root: &Path, files: &Files) {
    for (path, bytes) in files {
        let path = root.join(path);
        fs::create_dir_all(path.parent().expect("files are in folders")).expect("create folder");
        fs::write(&path, bytes).unwrap_or_else(|e| panic!("write {}: {e}", path.display()));
    }
}

/// Input files on disk that the generator no longer makes.
fn stale_inputs(root: &Path, layout: &Layout, files: &Files) -> Vec<String> {
    let Ok(entries) = fs::read_dir(root.join(layout.inputs)) else {
        return Vec::new();
    };
    entries
        .map(|e| {
            format!(
                "{}/{}",
                layout.inputs,
                e.expect("read folder").file_name().to_string_lossy()
            )
        })
        .filter(|path| path.ends_with(".txt") && !files.contains_key(path))
        .collect()
}

fn corpus(root: &Path, check: bool) -> ExitCode {
    let files = committed_corpus();
    let stale = stale_inputs(root, &CORPUS, &files);
    if check {
        let changed = files
            .iter()
            .filter(|(path, bytes)| fs::read(root.join(path)).ok().as_ref() != Some(bytes))
            .map(|(path, _)| path);
        let wrong: Vec<&String> = changed.chain(&stale).collect();
        if wrong.is_empty() {
            return ExitCode::SUCCESS;
        }
        // stdout, because `make corpus` hides the library's log on stderr.
        println!("Synthetic corpus is out of date; run `make corpus`. Differing files: {wrong:#?}");
        return ExitCode::FAILURE;
    }
    write_files(root, &files);
    for path in stale {
        fs::remove_file(root.join(path)).expect("remove stale input");
    }
    println!("Wrote {} files", files.len());
    ExitCode::SUCCESS
}

/// How many of the tableaux show each feature: a missing or rare one means the generator should
/// change.
fn print_feature_counts(tableaux: &[Content]) {
    let mut counts: BTreeMap<Feature, usize> = BTreeMap::new();
    for feature in tableaux.iter().flat_map(features::features) {
        *counts.entry(feature).or_default() += 1;
    }
    for ((algorithm, name), count) in counts {
        println!("{count:6}  {}: {name}", algorithm.id());
    }
}

/// A sweep runs every tableau through each algorithm once, so the report options are spread over
/// the algorithms: between them, all optional sections appear.
fn sweep_run(algorithm: Algorithm, shown: &BTreeSet<Feature>) -> Run {
    let run = Run::new(algorithm);
    match algorithm {
        Algorithm::Rcd => {
            let run = run
                .with("", json!({"save_sorted": true}))
                .side_files(&["HowIRanked*.txt", "StringencyRelations*.txt"]);
            if features::lacks_tableaux(shown) {
                run // VB6 writes the sorted file while printing tableaux
            } else {
                run.side_files(&["*Sorted.txt"])
            }
        }
        Algorithm::Bcd => run.with("", json!({"show_details": true})),
        Algorithm::Lfcd => run.with("", json!({"use_mib": true, "show_details": true})),
        Algorithm::FactorialTypology => {
            run.with("", json!({"include_tableaux": true, "include_fred": true}))
        }
        Algorithm::MaxEnt | Algorithm::Gla | Algorithm::Nhg => run,
    }
}

fn sweep(root: &Path, seed: u64, count: usize) {
    let tableaux = random_tableaux(seed, count);
    let fixtures: Vec<Fixture> = tableaux
        .iter()
        .enumerate()
        .map(|(i, content)| {
            let shown = features::features(content);
            random_fixture(
                format!("Sweep{seed}n{}", i + 1),
                content,
                "Random sweep",
                SWEEP_ALGORITHMS.map(|a| sweep_run(a, &shown)).to_vec(),
            )
        })
        .collect();
    if root.join(SWEEP_DIR).exists() {
        fs::remove_dir_all(root.join(SWEEP_DIR)).expect("clear the previous sweep");
    }
    let description = format!("Random sweep, seed {seed}, {count} tableaux");
    write_files(
        root,
        &corpus_files(&SWEEP, SWEEP_MANIFEST, &description, &fixtures),
    );
    print_feature_counts(&tableaux);
}

fn main() -> ExitCode {
    let args: Vec<String> = std::env::args().skip(1).collect();
    let args: Vec<&str> = args.iter().map(String::as_str).collect();
    let root = repo_root();
    match args[..] {
        ["corpus"] => corpus(&root, false),
        ["corpus", "--check"] => corpus(&root, true),
        ["sweep", seed, count] => {
            let (Ok(seed), Ok(count)) = (seed.parse(), count.parse()) else {
                eprintln!("seed and count must be whole numbers");
                return ExitCode::FAILURE;
            };
            sweep(&root, seed, count);
            ExitCode::SUCCESS
        }
        _ => {
            eprintln!("usage: gen_corpus corpus [--check] | sweep <seed> <count>");
            ExitCode::FAILURE
        }
    }
}
