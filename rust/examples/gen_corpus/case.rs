//! Building blocks: a synthetic input file and the manifest cases that use it.

use ot_soft::vb6::text::{InputEncoding, encode_output};
use serde_json::{Map, Value, json};

/// Constraint names, abbreviations and candidates of one input file, before formatting.
#[derive(Clone, Debug)]
pub struct Content {
    pub constraints: Vec<String>,
    pub forms: Vec<Form>,
}

#[derive(Clone, Debug)]
pub struct Form {
    pub input: String,
    pub candidates: Vec<Candidate>,
}

#[derive(Clone, Debug)]
pub struct Candidate {
    pub name: String,
    /// As written in the file, so that fractional and odd frequencies are possible.
    pub frequency: String,
    pub violations: Vec<i32>,
}

/// A form for [`content`]: input, then (candidate, frequency, violations separated by spaces).
pub type FormSpec<'a> = (&'a str, &'a [(&'a str, &'a str, &'a str)]);

/// Compact way to write a tableau. Constraints are separated by spaces.
pub fn content(constraints: &str, forms: &[FormSpec]) -> Content {
    let constraints: Vec<String> = constraints.split(' ').map(String::from).collect();
    let forms = forms
        .iter()
        .map(|(input, candidates)| Form {
            input: input.to_string(),
            candidates: candidates
                .iter()
                .map(|(name, frequency, violations)| {
                    let violations: Vec<i32> = violations
                        .split(' ')
                        .map(|v| v.parse().expect("violations are integers"))
                        .collect();
                    assert_eq!(violations.len(), constraints.len(), "{input}/{name}");
                    Candidate {
                        name: name.to_string(),
                        frequency: frequency.to_string(),
                        violations,
                    }
                })
                .collect(),
        })
        .collect();
    Content { constraints, forms }
}

impl Content {
    /// The ordinary file layout: names, abbreviations (the same), one row per candidate, the
    /// input only on its first row, and blanks for zeros.
    pub fn to_text(&self) -> String {
        let blank_zero = |v: &str| {
            if v == "0" {
                String::new()
            } else {
                v.to_string()
            }
        };
        let header = format!("\t\t\t{}\n", self.constraints.join("\t"));
        let rows = self.forms.iter().flat_map(|form| {
            form.candidates.iter().enumerate().map(|(i, c)| {
                let input = if i == 0 { form.input.as_str() } else { "" };
                let violations: Vec<String> = (c.violations.iter())
                    .map(|v| blank_zero(&v.to_string()))
                    .collect();
                format!(
                    "{input}\t{}\t{}\t{}\n",
                    c.name,
                    blank_zero(&c.frequency),
                    violations.join("\t")
                )
            })
        });
        header.repeat(2) + &rows.collect::<String>()
    }
}

/// Encode text as VB6-style file content: CRLF, Windows-1252.
pub fn vb6_bytes(text: &str) -> Vec<u8> {
    encode_output(&text.replace('\n', "\r\n"), InputEncoding::Windows1252)
        .expect("synthetic files only use Windows-1252 characters")
}

/// An input file with the manifest cases that run it.
pub struct Fixture {
    /// File stem; also names the golden folder and starts the case ids.
    pub name: String,
    /// The behavior this fixture exists to test.
    pub covers: String,
    pub input: Vec<u8>,
    pub apriori: Option<Vec<u8>>,
    /// A custom learning schedule (GLA and NHG).
    pub schedule: Option<Vec<u8>>,
    pub runs: Vec<Run>,
}

impl Fixture {
    pub fn new(name: &str, covers: &str, input: &Content, runs: Vec<Run>) -> Self {
        Self::raw(name, covers, vb6_bytes(&input.to_text()), runs)
    }

    /// A fixture whose file layout is itself under test.
    pub fn raw(name: &str, covers: &str, input: Vec<u8>, runs: Vec<Run>) -> Self {
        Fixture {
            name: name.to_string(),
            covers: covers.to_string(),
            input,
            apriori: None,
            schedule: None,
            runs,
        }
    }

    pub fn apriori(mut self, table: &str) -> Self {
        self.apriori = Some(vb6_bytes(table));
        self
    }

    pub fn schedule(mut self, table: &str) -> Self {
        self.schedule = Some(vb6_bytes(table));
        self
    }
}

#[derive(Clone, Copy, Debug, PartialEq, Eq, PartialOrd, Ord)]
pub enum Algorithm {
    Rcd,
    Bcd,
    Lfcd,
    MaxEnt,
    FactorialTypology,
    Gla,
    Nhg,
}

impl Algorithm {
    /// Name in the manifest.
    pub fn id(self) -> &'static str {
        match self {
            Algorithm::Rcd => "rcd",
            Algorithm::Bcd => "bcd",
            Algorithm::Lfcd => "lfcd",
            Algorithm::MaxEnt => "maxent",
            Algorithm::FactorialTypology => "factorial_typology",
            Algorithm::Gla => "gla",
            Algorithm::Nhg => "nhg",
        }
    }

    /// Every parameter is explicit, because VB6's settings and Rust's defaults differ.
    fn default_params(self) -> Value {
        let ranking = json!({
            "include_fred": true, "use_mib": false, "show_details": false,
            "include_mini_tableaux": true, "diagnostics": true,
        });
        let learner = json!({
            "trials": 2000, "initial_plasticity": 2, "final_plasticity": 0.002,
            "test_trials": 2000, "include_tableaux": false,
        });
        match self {
            Algorithm::Rcd | Algorithm::Bcd | Algorithm::Lfcd => ranking,
            Algorithm::MaxEnt => json!({
                "iterations": 100, "weight_min": 0.0, "weight_max": 50.0, "use_prior": false,
                "sigma_squared": 1.0,
            }),
            Algorithm::FactorialTypology => json!({
                "include_full_listing": true, "include_tableaux": false, "include_fred": false,
                "use_mib": false, "show_details": false, "include_mini_tableaux": true,
            }),
            Algorithm::Gla | Algorithm::Nhg => learner,
        }
    }

    /// Answers to the MsgBoxes VB6 can show in a normal run. Those that appear are recorded and
    /// compared with Rust's warnings, so listing one that never appears hides nothing.
    fn dialogs(self, merge_duplicates: bool) -> Vec<Value> {
        let rule = |pattern: &str, button: &str| json!({"match": pattern, "button": button});
        let apriori = rule("a priori rankings (file|table)", "OK");
        let duplicates = rule(
            "exactly the same violations",
            if merge_duplicates { "Yes" } else { "No" },
        );
        let multiple = rule("can't deal with multiple winners", "Yes");
        match self {
            Algorithm::Rcd | Algorithm::Lfcd => vec![multiple, apriori],
            Algorithm::Bcd => vec![multiple, rule("selected arbitrarily among tied", "OK")],
            Algorithm::FactorialTypology => vec![duplicates, apriori],
            Algorithm::Gla => vec![duplicates, apriori, rule("exact frequency matching", "OK")],
            Algorithm::Nhg => vec![rule("exact frequency matching", "OK")],
            Algorithm::MaxEnt => vec![],
        }
    }
}

/// One manifest case of a fixture.
#[derive(Clone)]
pub struct Run {
    pub algorithm: Algorithm,
    /// Distinguishes runs of the same algorithm; may be empty.
    variant: String,
    params: Map<String, Value>,
    side_files: Vec<&'static str>,
    html: bool,
    expected_error: Option<(&'static str, &'static str)>,
    /// The outcome doesn't depend on the learner's random draws, so numbers are compared too.
    exact: bool,
    skip: Option<&'static str>,
    ignore_sections: Vec<&'static str>,
}

impl Run {
    pub fn new(algorithm: Algorithm) -> Self {
        let Value::Object(params) = algorithm.default_params() else {
            unreachable!("default_params builds an object")
        };
        let side_files = match algorithm {
            Algorithm::MaxEnt => vec!["*HistoryOfWeights.txt", "*HistoryOfOutputProbabilities.txt"],
            _ => vec![],
        };
        Run {
            algorithm,
            variant: String::new(),
            params,
            side_files,
            html: false,
            expected_error: None,
            exact: false,
            skip: None,
            ignore_sections: vec![],
        }
    }

    /// Name this run and change some of its parameters (`changes` is a JSON object).
    pub fn with(mut self, variant: &str, changes: Value) -> Self {
        let Value::Object(changes) = changes else {
            panic!("changes must be a JSON object")
        };
        self.variant = variant.to_string();
        self.params.extend(changes);
        self
    }

    pub fn html(mut self) -> Self {
        self.html = true;
        self
    }

    pub fn side_files(mut self, globs: &[&'static str]) -> Self {
        self.side_files.extend(globs);
        self
    }

    /// For learners: compare the numbers too. Only for inputs whose outcome is the same whatever
    /// the random draws.
    pub fn exact(mut self) -> Self {
        self.exact = true;
        self
    }

    /// Sections (by part of their heading) where Rust differs from VB6 on purpose.
    pub fn ignore_sections(mut self, headings: &[&'static str]) -> Self {
        self.ignore_sections = headings.to_vec();
        self
    }

    /// Collected from VB6 but not compared, for this reason.
    pub fn skip(mut self, reason: &'static str) -> Self {
        self.skip = Some(reason);
        self
    }

    /// VB6 fails here with this `CaseStatus`, and Rust must return this error code. No side
    /// files are expected from a failed run.
    pub fn fails(mut self, vb6_status: &'static str, rust_code: &'static str) -> Self {
        self.expected_error = Some((vb6_status, rust_code));
        self.side_files.clear();
        self
    }

    fn label(&self) -> String {
        let format = if self.html { "html" } else { "" };
        [self.algorithm.id(), &self.variant, format]
            .iter()
            .filter(|part| !part.is_empty())
            .copied()
            .collect::<Vec<_>>()
            .join("_")
    }
}

/// Where a corpus lives, relative to the repo root.
pub struct Layout {
    pub inputs: &'static str,
    pub golden: &'static str,
    pub id_prefix: &'static str,
}

/// Path of a fixture's file, relative to the repo root: `suffix` is empty for the input itself.
pub fn input_path(layout: &Layout, fixture: &Fixture, suffix: &str) -> String {
    format!("{}/{}{suffix}.txt", layout.inputs, fixture.name)
}

pub const APRIORI_SUFFIX: &str = "_apriori";
pub const SCHEDULE_SUFFIX: &str = "_schedule";

/// The manifest cases of a fixture.
pub fn manifest_cases(layout: &Layout, fixture: &Fixture) -> Vec<Value> {
    fixture
        .runs
        .iter()
        .map(|run| {
            let label = run.label();
            let extension = if run.html { "htm" } else { "txt" };
            let mut case = json!({
                "id": format!("{}_{}_{label}", layout.id_prefix, fixture.name),
                "description": fixture.covers,
                "input_file": input_path(layout, fixture, ""),
                "apriori_file":
                    fixture.apriori.as_ref().map(|_| input_path(layout, fixture, APRIORI_SUFFIX)),
                "algorithm": run.algorithm.id(),
                "params": run.params,
                "golden_file":
                    format!("{}/{}/{label}.{extension}", layout.golden, fixture.name),
            });
            if run.html {
                case["format"] = json!("html");
            }
            if fixture.schedule.is_some() {
                case["schedule_file"] = json!(input_path(layout, fixture, SCHEDULE_SUFFIX));
            }
            if !run.ignore_sections.is_empty() {
                case["ignore_sections"] = json!(run.ignore_sections);
            }
            if let Some(reason) = run.skip {
                case["skip"] = json!(reason);
            }
            if matches!(run.algorithm, Algorithm::Gla | Algorithm::Nhg) && !run.exact {
                case["normalize"] = json!(["numbers"]);
                case["normalize_reason"] =
                    json!("The learner draws random numbers, so only the layout is comparable");
            }
            if let Some((vb6_status, rust_code)) = run.expected_error {
                case["expected_error"] = json!({"vb6_status": vb6_status, "rust_code": rust_code});
            } else {
                let merge = run.params.get("merge_duplicates") == Some(&json!(true));
                let dialogs = run.algorithm.dialogs(merge);
                if !dialogs.is_empty() {
                    case["dialogs"] = json!(dialogs);
                }
                if !run.side_files.is_empty() {
                    case["side_files"] = json!(run.side_files);
                }
            }
            case
        })
        .collect()
}
