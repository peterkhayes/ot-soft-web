//! Hand-written fixtures: one small input per behavior, run only through the algorithms that
//! the behavior concerns.

use crate::case::{Algorithm, Content, Fixture, Run, content, vb6_bytes};
use serde_json::{Value, json};

pub fn all() -> Vec<Fixture> {
    [
        parser(),
        classical(),
        factorial_typology(),
        maxent(),
        learners(),
    ]
    .into_iter()
    .flatten()
    .collect()
}

fn rcd() -> Run {
    Run::new(Algorithm::Rcd)
}
fn bcd() -> Run {
    Run::new(Algorithm::Bcd)
}
fn lfcd() -> Run {
    Run::new(Algorithm::Lfcd)
}
fn ft() -> Run {
    Run::new(Algorithm::FactorialTypology)
}
/// 100 iterations; the history side files also show every earlier iteration.
fn max_ent() -> Run {
    Run::new(Algorithm::MaxEnt)
}

/// RCD with the file that shows how the input was read, back in input-file form.
fn rcd_sorted() -> Run {
    rcd()
        .with("", json!({"save_sorted": true}))
        .side_files(&["*Sorted.txt"])
}

/// A constraint-by-constraint a priori table with `cell` in the given (row, column) places.
fn apriori_table(names: &str, cells: &[(&str, &str, &str)]) -> String {
    let names: Vec<&str> = names.split(' ').collect();
    let cell = |row: &str, column: &str| {
        cells
            .iter()
            .find(|(r, c, _)| *r == row && *c == column)
            .map_or("", |(_, _, value)| value)
    };
    let rows = names.iter().map(|row| {
        let row_cells: Vec<&str> = names.iter().map(|column| cell(row, column)).collect();
        format!("{row}\t{}\n", row_cells.join("\t"))
    });
    format!("\t{}\n", names.join("\t")) + &rows.collect::<String>()
}

// ── Input-file layout ────────────────────────────────────────────────────────

fn parser() -> Vec<Fixture> {
    let text = |name, covers, text: &str, runs| Fixture::raw(name, covers, vb6_bytes(text), runs);
    let simple = "\t\t\t*A\tMax\n\t\t\t*A\tMax\nx\ty\t1\t\t1\n\tz\t\t1\t\n";
    vec![
        text(
            "BlankMiddleName",
            "A blank constraint name keeps its column; one trailing header tab is dropped",
            "\t\t\t*A\t\tMax\t\n\t\t\t*A\t\tMax\t\nx\ty\t1\t\t1\t1\n\tz\t\t1\t\t\n",
            vec![rcd_sorted()],
        ),
        text(
            "TwoTrailingHeaderTabs",
            "Two trailing header tabs add an empty constraint",
            "\t\t\t*A\tMax\t\t\n\t\t\t*A\tMax\t\t\nx\ty\t1\t\t1\n\tz\t\t1\t\n",
            vec![rcd_sorted()],
        ),
        text(
            "ShortAbbreviationRow",
            "Missing abbreviations are filled in from the full names",
            "\t\t\t*Alpha\t*Beta\tMax(t)\n\t\t\t*A\nx\ty\t1\t\t\t1\n\tz\t\t1\t1\t\n",
            vec![rcd_sorted()],
        ),
        text(
            "BlankMiddleAbbreviation",
            "A blank cell inside the abbreviation row stays blank",
            "\t\t\t*Alpha\t*Beta\tMax(t)\n\t\t\t*A\t\tMax\nx\ty\t1\t\t\t1\n\tz\t\t1\t1\t\n",
            vec![rcd_sorted()],
        ),
        text(
            "LongAbbreviationRow",
            "More abbreviations than names: the file is refused",
            "\t\t\t*A\tMax\n\t\t\t*A\tMax\tDep\nx\ty\t1\t\t1\n\tz\t\t1\t\n",
            vec![rcd().fails("runtime_error", "constraint_name_mismatch")],
        ),
        text(
            "NoAbbreviationRow",
            "Second row is data: names double as abbreviations",
            "\t\t\t*A\tMax\nx\ty\t1\t\t1\n\tz\t\t1\t\nw\tu\t1\t\t1\n\tv\t\t1\t\n",
            vec![rcd_sorted()],
        ),
        text(
            "OneCellAbbreviationRow",
            "Second row has a single cell: refused",
            "\t\t\t*A\tMax\nx\nx\ty\t1\t\t1\n\tz\t\t1\t\n",
            vec![rcd().fails("runtime_error", "input_file_program_error")],
        ),
        text(
            "NoAbbreviationRowOneInput",
            "Second row is data and holds the only input: VB6 counts none and refuses the file",
            "\t\t\t*A\tMax\nx\ty\t1\t\t1\n\tz\t\t1\t\n",
            vec![rcd().fails("dialog", "no_input_forms")],
        ),
        text(
            "InputOnlyRow",
            "An input alone on its row: refused",
            "\t\t\t*A\tMax\n\t\t\t*A\tMax\nx\ty\t1\t\t1\n\tz\t\t1\t\nw\n\tu\t1\t\t1\n",
            vec![rcd().fails("runtime_error", "input_file_program_error")],
        ),
        text(
            "EmptyCandidate",
            "A candidate with an empty name is still a candidate",
            "\t\t\t*A\tMax\n\t\t\t*A\tMax\nx\ty\t1\t\t1\n\t\t\t1\t\n\tz\t\t2\t\n",
            vec![rcd_sorted()],
        ),
        text(
            "CandidateBeforeInput",
            "A candidate row before the first input",
            "\t\t\t*A\tMax\n\t\t\t*A\tMax\n\tq\t1\t1\t\nx\ty\t1\t\t1\n\tz\t\t1\t\n",
            vec![rcd_sorted()],
        ),
        text(
            "OddFrequencies",
            "Frequencies read by Val: 0.5, 1.0, -1, 2abc and blank",
            "\t\t\t*A\tMax\n\t\t\t*A\tMax\nx\ta\t0.5\t1\t\n\tb\t1.0\t\t1\n\
             w\tc\t-1\t1\t\n\td\t2abc\t\t1\n\te\t\t1\t1\n",
            vec![
                rcd_sorted(),
                max_ent().fails("runtime_error", "maxent_log_of_negative"),
            ],
        ),
        text(
            "OddViolations",
            "Violations read by IsNumeric + Val into a Long: decimals, 1,000, -2, x, spaces",
            "\t\t\tC1\tC2\tC3\tC4\tC5\tC6\tC7\n\t\t\tC1\tC2\tC3\tC4\tC5\tC6\tC7\n\
             x\ta\t1\t\t\t\t\t\t\t\n\tb\t\t1.0\t1.5\t2.5\t1,000\t-2\tx\t 3 \n",
            vec![rcd_sorted()],
        ),
        text(
            "ExtraViolationColumn",
            "More violation columns than constraints: the file is refused",
            "\t\t\t*A\tMax\n\t\t\t*A\tMax\nx\ty\t1\t\t1\n\tz\t\t1\t\t1\n",
            vec![rcd().fails("dialog", "too_many_violation_columns")],
        ),
        text(
            "LineOfSpaces",
            "A line of spaces is a one-cell data row, not a blank line: refused",
            "\t\t\t*A\tMax\n\t\t\t*A\tMax\nx\ty\t1\t\t1\n   \n\tz\t\t1\t\n",
            vec![rcd().fails("runtime_error", "input_file_program_error")],
        ),
        text(
            "BlankLines",
            "Empty lines and lines of tabs are skipped",
            "\t\t\t*A\tMax\n\t\t\t*A\tMax\n\nx\ty\t1\t\t1\n\t\t\t\t\n\tz\t\t1\t\n\n",
            vec![rcd_sorted()],
        ),
        text(
            "UntrimmedNames",
            "Names keep their spaces, so ' Max' is not a Faithfulness constraint",
            "\t\t\t*A\t Max\n\t\t\t*A \t Max\n x\t y \t1\t\t1\n\t z\t\t1\t\n",
            vec![rcd_sorted(), bcd()],
        ),
        text(
            "QuotedCells",
            "Excel-style quoted cells are not unquoted",
            "\t\t\t\"*A, B\"\tMax\n\t\t\t\"*A, B\"\tMax\nx\t\"y, \"\"q\"\"\"\t1\t\t1\n\tz\t\t1\t\n",
            vec![rcd_sorted()],
        ),
        text(
            "DuplicateInputs",
            "The same input twice makes two forms",
            "\t\t\t*A\tMax\n\t\t\t*A\tMax\nx\ty\t1\t\t1\n\tz\t\t1\t\nx\ty\t1\t\t1\n\tz\t\t2\t\n",
            vec![rcd_sorted()],
        ),
        text(
            "AccentedNames",
            "Windows-1252 letters in every kind of name; columns are padded by character",
            "\t\t\t*Voix\u{E9}\tMax(\u{F0})\tD\u{E9}p\n\t\t\t*V\u{E9}\tMx\u{F0}\tD\u{E9}p\n\
             \u{E6}t\t\u{F8}t\t1\t\t1\t\n\t\u{E6}\u{F1}\t\t1\t\t1\n",
            vec![
                rcd_sorted(),
                rcd().with("", json!({})).html(),
                ft(),
                max_ent(),
            ],
        ),
        Fixture::raw(
            "CrLineEndings",
            "Lines end with a lone CR",
            simple.replace('\n', "\r").into_bytes(),
            vec![rcd_sorted()],
        ),
        Fixture::raw(
            "Utf8Bom",
            "A UTF-8 byte order mark in the unused first cell",
            [b"\xEF\xBB\xBF".to_vec(), vb6_bytes(simple)].concat(),
            vec![rcd_sorted()],
        ),
        text(
            "NoConstraints",
            "Headers without constraint names",
            "\t\t\n\t\t\nx\ty\t1\n\tz\t\n",
            vec![rcd().fails("dialog", "no_constraints")],
        ),
        text(
            "NoInputs",
            "Headers without data rows",
            "\t\t\t*A\tMax\n\t\t\t*A\tMax\n",
            vec![rcd().fails("dialog", "no_input_forms")],
        ),
    ]
}

// ── RCD, BCD, LFCD ───────────────────────────────────────────────────────────

/// A minimal pair: the winner violates only `low`, its rival only `high`, so `high >> low`.
fn minimal_pair(index: usize, constraints: usize, high: usize, low: usize) -> Content {
    let violations = |violated: usize| -> String {
        (0..constraints)
            .map(|c| if c == violated { "1" } else { "0" })
            .collect::<Vec<_>>()
            .join(" ")
    };
    let names: Vec<String> = (1..=constraints).map(|c| format!("C{c}")).collect();
    let (winner, rival) = (violations(low), violations(high));
    content(
        &names.join(" "),
        &[(
            &format!("in{index}"),
            &[
                (&format!("win{index}"), "1", &winner),
                (&format!("lose{index}"), "0", &rival),
            ],
        )],
    )
}

/// One tableau from several over the same constraints.
fn merge(parts: Vec<Content>) -> Content {
    let constraints = parts[0].constraints.clone();
    let forms = parts.into_iter().flat_map(|p| p.forms).collect();
    Content { constraints, forms }
}

/// `forward` minimal pairs for C1 >> C2 and `backward` for C2 >> C1.
fn contradiction(forward: usize, backward: usize) -> Content {
    let pairs = (0..forward)
        .map(|_| (0, 1))
        .chain((0..backward).map(|_| (1, 0)));
    merge(
        pairs
            .enumerate()
            .map(|(i, (high, low))| minimal_pair(i + 1, 2, high, low))
            .collect(),
    )
}

fn classical() -> Vec<Fixture> {
    let three = || vec![rcd(), bcd(), lfcd()];
    // C1 is always satisfied by winners, so ranking fails at stratum 2, not 1.
    let cycle = merge(vec![
        minimal_pair(1, 4, 1, 2),
        minimal_pair(2, 4, 2, 3),
        minimal_pair(3, 4, 3, 1),
        minimal_pair(4, 4, 0, 1),
    ]);
    let quiet = json!({"diagnostics": false});
    let how = |run: Run| run.side_files(&["HowIRanked*.txt"]);
    let mib_details = json!({"use_mib": true, "show_details": true});
    let long_names = "*ComplexOnsetCluster *VoicedObstruentCoda *NasalVoicelessStop \
                      Max(consonant) Dep(epentheticvowel) Ident(voicing)";
    let long = content(
        &long_names.replace("  ", " "),
        &[
            (
                "banda",
                &[
                    ("banda", "1", "0 0 0 0 0 1"),
                    ("bada", "0", "0 0 1 0 0 0"),
                    ("bandad", "0", "0 1 0 0 0 0"),
                ],
            ),
            (
                "stra",
                &[
                    ("sta", "1", "0 0 0 1 0 0"),
                    ("stra", "0", "1 0 0 0 0 0"),
                    ("satara", "0", "0 0 0 0 2 0"),
                ],
            ),
        ],
    );

    vec![
        Fixture::new(
            "IdenticalRival",
            "A rival with the winner's violations: no grammar is possible",
            &content(
                "*A Max",
                &[(
                    "x",
                    &[("y", "1", "0 1"), ("z", "0", "0 1"), ("w", "0", "1 0")],
                )],
            ),
            vec![rcd(), rcd().html(), bcd()],
        ),
        Fixture::new(
            "BoundingRival",
            "A rival that harmonically bounds the winner, and another form with two problems",
            &content(
                "*A Max Dep",
                &[
                    (
                        "x",
                        &[
                            ("y", "1", "0 1 1"),
                            ("z", "0", "0 1 0"),
                            ("w", "0", "1 0 0"),
                        ],
                    ),
                    (
                        "v",
                        &[
                            ("t", "1", "1 0 0"),
                            ("u", "0", "0 0 0"),
                            ("s", "0", "1 0 0"),
                        ],
                    ),
                ],
            ),
            vec![rcd(), rcd().html(), lfcd()],
        ),
        Fixture::new(
            "MultipleWinners",
            "Frequencies 3, 5, 0: the second candidate becomes the winner",
            &content(
                "*A Max Dep",
                &[(
                    "x",
                    &[
                        ("a", "3", "1 0 0"),
                        ("b", "5", "0 1 0"),
                        ("c", "0", "0 1 1"),
                    ],
                )],
            ),
            vec![rcd_sorted(), rcd().html(), bcd(), lfcd()],
        ),
        Fixture::new(
            "TiedWinners",
            "Frequencies 5, 5, 0: the first-listed candidate wins the tie",
            &content(
                "*A Max Dep",
                &[(
                    "x",
                    &[
                        ("a", "5", "0 1 0"),
                        ("b", "5", "1 0 0"),
                        ("c", "0", "0 1 1"),
                    ],
                )],
            ),
            vec![rcd_sorted(), bcd()],
        ),
        Fixture::new(
            "FractionalWinners",
            "Frequencies 0.4 and 0.6",
            &content(
                "*A Max Dep",
                &[(
                    "x",
                    &[
                        ("a", "0.4", "1 0 0"),
                        ("b", "0.6", "0 1 0"),
                        ("c", "0", "0 1 1"),
                    ],
                )],
            ),
            vec![rcd_sorted()],
        ),
        Fixture::new(
            "FormWithoutWinner",
            "A form whose frequencies are all zero, among normal forms",
            &content(
                "*A Max Dep",
                &[
                    ("x", &[("y", "1", "0 1 0"), ("z", "0", "1 0 0")]),
                    ("v", &[("t", "0", "1 0 0"), ("u", "0", "0 0 1")]),
                ],
            ),
            vec![rcd_sorted(), bcd(), lfcd()],
        ),
        Fixture::new(
            "RedundantConstraints",
            "Two constraints do the same work: each is unnecessary, but not both",
            &content(
                "C1 C2 Max",
                &[("x", &[("y", "1", "0 0 0"), ("z", "0", "1 1 0")])],
            ),
            vec![rcd()],
        ),
        Fixture::new(
            "MarkednessViolatedByWinner",
            "The winner violates an unnecessary Markedness constraint: no Faithfulness remark",
            &content(
                "*A *B *C",
                &[("x", &[("y", "1", "1 0 0"), ("z", "0", "0 1 1")])],
            ),
            vec![rcd(), rcd().html()],
        ),
        Fixture::new(
            "FailsAtStratum2",
            "Three-way ranking cycle found at stratum 2",
            &cycle,
            three()
                .into_iter()
                .flat_map(|run| {
                    let off = run.clone().with("no_diagnostics", quiet.clone());
                    [run, off]
                })
                .chain([
                    rcd().html(),
                    rcd().with("no_diagnostics", quiet.clone()).html(),
                    rcd()
                        .with("sorted", json!({"save_sorted": true}))
                        .side_files(&["*Sorted.txt", "HowIRanked*.txt"]),
                ])
                .collect(),
        ),
        Fixture::new(
            "Contradiction1And1",
            "Failure localized by one minimal pair in each direction",
            &contradiction(1, 1),
            vec![rcd(), rcd().html()],
        ),
        Fixture::new(
            "Contradiction5And1",
            "Five minimal pairs in the first direction: the empty fifth evidence slot",
            &contradiction(5, 1),
            vec![rcd()],
        ),
        Fixture::new(
            "Contradiction1And5",
            "Five minimal pairs in the second direction",
            &contradiction(1, 5),
            vec![rcd()],
        ),
        Fixture::new(
            "Contradiction6And1",
            "Six minimal pairs in the first direction: the sixth has no derivation line",
            &contradiction(6, 1),
            vec![rcd()],
        ),
        Fixture::new(
            "Contradiction1And6",
            "Six minimal pairs in the second direction overflow VB6's evidence array",
            &contradiction(1, 6),
            vec![rcd().fails("runtime_error", "minimal_pairs_overflow")],
        ),
        Fixture::new(
            "SixMinimalPairs",
            "Six minimal pairs for one ranking that holds",
            &contradiction(6, 0),
            vec![rcd()],
        ),
        Fixture::new(
            "TenViolations",
            "Counts of 10 or more: numbers instead of asterisks in HTML, fatal and not",
            &content(
                "*A Max Dep",
                &[
                    (
                        "p",
                        &[
                            ("q", "1", "10 0 2"),
                            ("r", "0", "12 0 0"),
                            ("s", "0", "9 11 10"),
                        ],
                    ),
                    ("t", &[("u", "1", "0 0 12"), ("v", "0", "10 1 13")]),
                ],
            ),
            vec![
                rcd(),
                rcd().html(),
                rcd().with("all", json!({"axis_mode": "all"})).html(),
            ],
        ),
        Fixture::new(
            "TwinFaithfulness",
            "Two Faithfulness constraints with identical columns: BCD must choose between them",
            &content(
                "*A *B Max(x) Max(y)",
                &[
                    ("p", &[("q", "1", "0 1 0 0"), ("r", "0", "0 0 1 1")]),
                    ("s", &[("t", "1", "1 0 0 0"), ("u", "0", "0 1 0 0")]),
                ],
            ),
            vec![how(bcd()), how(lfcd())],
        ),
        Fixture::new(
            "FaithfulnessNames",
            "Which names count as Faithfulness: F: (not f:), Id(, *Map, FAITH, MAP",
            &content(
                "*A F:Onset f:low Id(voice) *Map(p,b) FAITH Fricative MAP(x)",
                &[(
                    "p",
                    &[
                        ("q", "1", "1 0 0 0 0 0 0 0"),
                        ("r", "0", "0 1 0 0 1 0 1 0"),
                        ("s", "0", "0 0 1 1 0 1 0 1"),
                    ],
                )],
            ),
            vec![how(bcd()), how(lfcd())],
        ),
        Fixture::new(
            "BcdFinalTie",
            "BCD ties between Faithfulness constraints only in the last choice",
            &content(
                "*A Max Dep",
                &[("p", &[("q", "1", "1 0 0"), ("r", "0", "0 1 1")])],
            ),
            vec![how(bcd())],
        ),
        Fixture::new(
            "BcdEarlyTie",
            "BCD ties between Faithfulness constraints with more strata to come",
            &content(
                "*A *B Max Dep Ident",
                &[
                    ("p", &[("q", "1", "1 0 0 0 0"), ("r", "0", "0 0 1 1 0")]),
                    ("s", &[("t", "1", "0 1 0 0 0"), ("u", "0", "1 0 0 0 0")]),
                    ("v", &[("w", "1", "0 0 0 0 1"), ("y", "0", "0 1 0 0 0")]),
                ],
            ),
            vec![how(bcd())],
        ),
        Fixture::new(
            "RivalSortOrder",
            "Rivals with violations [1,0], [1,0], [0,0]: the exchange sort is unstable",
            &content(
                "*A Max Dep",
                &[(
                    "x",
                    &[
                        ("w", "1", "0 1 0"),
                        ("first", "0", "1 0 0"),
                        ("second", "0", "1 0 0"),
                        ("third", "0", "0 1 1"),
                    ],
                )],
            ),
            vec![
                rcd_sorted(),
                rcd()
                    .with(
                        "unsorted_side_file",
                        json!({"save_sorted": true, "sort_candidates": false}),
                    )
                    .side_files(&["*Sorted.txt"]),
            ],
        ),
        Fixture::new(
            "NoLoserPreferrers",
            "Every winner is perfect: nothing to argue for",
            &content(
                "*A Max",
                &[(
                    "x",
                    &[("y", "1", "0 0"), ("z", "0", "1 0"), ("w", "0", "0 2")],
                )],
            ),
            vec![rcd(), rcd().with("mib", mib_details.clone()), bcd(), lfcd()],
        ),
        Fixture::new(
            "NoMiniTableaux",
            "Every pair has two winner-preferring constraints, so no mini-tableau qualifies",
            &content(
                "*A *B Max Dep",
                &[
                    ("x", &[("y", "1", "0 0 1 0"), ("z", "0", "1 1 0 0")]),
                    ("v", &[("t", "1", "0 0 0 1"), ("u", "0", "1 1 0 0")]),
                ],
            ),
            vec![rcd(), rcd().with("mib", mib_details), rcd().html()],
        ),
        Fixture::new(
            "WideTableaux",
            "Labels longer than 75 characters: tableaux with switched axes",
            &long,
            vec![
                rcd()
                    .with("where_needed", json!({"axis_mode": "where_needed"}))
                    .html(),
                rcd().with("all", json!({"axis_mode": "all"})).html(),
                ft().with(
                    "where_needed",
                    json!({"include_tableaux": true, "axis_mode": "where_needed"}),
                ),
            ],
        ),
        Fixture::new(
            "AprioriLaterStratum",
            "An a priori ranking whose upper constraint is only ranked at stratum 2",
            &content(
                "C1 C2 C3",
                &[
                    ("x", &[("y", "1", "0 1 0"), ("z", "0", "1 0 0")]),
                    ("v", &[("t", "1", "0 0 1"), ("u", "0", "0 0 2")]),
                ],
            ),
            vec![rcd(), lfcd(), rcd().html()],
        )
        .apriori(&apriori_table("C1 C2 C3", &[("C2", "C3", "1")])),
        Fixture::new(
            "AprioriWithSubsetProblem",
            "A bounded winner while a priori rankings are on",
            &content("*A Max", &[("x", &[("y", "1", "0 1"), ("z", "0", "0 0")])]),
            vec![rcd()],
        )
        .apriori(&apriori_table("*A Max", &[("*A", "Max", "1")])),
        Fixture::new(
            "AprioriRankingFails",
            "Data and a priori rankings contradict each other",
            &content("*A Max", &[("x", &[("y", "1", "0 1"), ("z", "0", "1 0")])]),
            vec![rcd(), lfcd()],
        )
        .apriori(&apriori_table("*A Max", &[("Max", "*A", "1")])),
        Fixture::new(
            "AprioriHeaderMismatch",
            "An a priori table for other constraints: RCD stops, the others go on without it",
            &content("*A Max", &[("x", &[("y", "1", "0 1"), ("z", "0", "1 0")])]),
            vec![rcd().fails("dialog", "apriori_rejected"), lfcd(), ft()],
        )
        .apriori(&apriori_table("*A Dep", &[("*A", "Dep", "1")])),
    ]
}

// ── Factorial typology ───────────────────────────────────────────────────────

/// `count` constraints, enough for the printed number of grammars to change format.
fn many_constraints(count: usize) -> Content {
    let violating = |c: usize| -> String {
        let cells: Vec<&str> = (0..count).map(|i| if i == c { "1" } else { "0" }).collect();
        cells.join(" ")
    };
    let names: Vec<String> = (1..=count).map(|c| format!("C{c}")).collect();
    let (first, second, third) = (violating(0), violating(1), violating(count - 1));
    content(
        &names.join(" "),
        &[(
            "x",
            &[("a", "1", &first), ("b", "0", &second), ("c", "0", &third)],
        )],
    )
}

fn factorial_typology() -> Vec<Fixture> {
    let duplicates = content(
        "*A Max Dep",
        &[
            (
                "x",
                &[
                    ("a", "1", "0 1 0"),
                    ("b", "0", "0 1 0"),
                    ("c", "0", "1 0 0"),
                    ("d", "0", "0 0 1"),
                ],
            ),
            (
                "y",
                &[
                    ("e", "1", "0 0 1"),
                    ("f", "0", "1 0 0"),
                    ("g", "0", "1 0 0"),
                    ("h", "0", "1 0 0"),
                ],
            ),
        ],
    );
    let two_forms = content(
        "*A Max Dep",
        &[
            (
                "x",
                &[
                    ("a", "1", "0 1 0"),
                    ("b", "0", "1 0 0"),
                    ("c", "0", "0 0 1"),
                ],
            ),
            ("y", &[("d", "1", "0 1 0"), ("e", "0", "2 0 0")]),
        ],
    );
    let full = json!({"include_tableaux": true, "include_fred": true});
    let mut fixtures = vec![
        Fixture::new(
            "FtFirstCandidateBounded",
            "The first candidate can never win, so later ones move up a place",
            &content(
                "*A Max",
                &[
                    (
                        "x",
                        &[("a", "0", "1 1"), ("b", "1", "1 0"), ("c", "0", "0 1")],
                    ),
                    (
                        "y",
                        &[("d", "1", "0 1"), ("e", "0", "1 0"), ("f", "0", "2 2")],
                    ),
                ],
            ),
            vec![ft()],
        ),
        Fixture::new(
            "FtTOrder",
            "Implications in both directions, across three forms",
            &content(
                "*A Max Dep",
                &[
                    ("x", &[("b1", "0", "1 0 0"), ("b2", "1", "0 1 0")]),
                    (
                        "y",
                        &[
                            ("c1", "1", "2 0 0"),
                            ("c2", "0", "0 1 0"),
                            ("c3", "0", "0 0 1"),
                        ],
                    ),
                    ("z", &[("d1", "0", "0 1 1"), ("d2", "1", "1 0 0")]),
                ],
            ),
            vec![
                ft().with(
                    "side_files",
                    json!({"ft_summary": true, "ft_compact": true}),
                )
                .side_files(&["*FTSum.txt", "*CompactSum.txt", "*TOrder.txt"]),
            ],
        ),
        Fixture::new(
            "FtSingleOutput",
            "A form with only one derivable candidate",
            &content(
                "*A Max",
                &[
                    ("x", &[("a", "1", "0 0"), ("b", "0", "1 0")]),
                    ("y", &[("c", "1", "0 1"), ("d", "0", "1 0")]),
                ],
            ),
            vec![ft()],
        ),
        Fixture::new(
            "FtOneForm",
            "One input form: there are no implications",
            &content("*A Max", &[("x", &[("a", "1", "0 1"), ("b", "0", "1 0")])]),
            vec![ft()],
        ),
        Fixture::new(
            "FtDuplicates",
            "Candidates with the same violations, kept or merged",
            &duplicates,
            vec![
                ft(),
                ft().with("tableaux", full.clone()),
                ft().with("merged", json!({"merge_duplicates": true})),
                ft().with(
                    "merged_tableaux",
                    json!({
                        "merge_duplicates": true, "include_tableaux": true, "include_fred": true,
                    }),
                ),
            ],
        ),
        Fixture::new(
            "FtAprioriMarks",
            "Any mark counts in an a priori table, even 0",
            &two_forms,
            vec![ft()],
        )
        .apriori(&apriori_table(
            "*A Max Dep",
            &[("*A", "Max", "0"), ("Max", "Dep", "x")],
        )),
        Fixture::new(
            "FtAprioriCycle",
            "A circular a priori table ends VB6",
            &two_forms,
            vec![
                ft().fails("dialog", "apriori_circular"),
                rcd().fails("dialog", "apriori_circular"),
            ],
        )
        .apriori(&apriori_table(
            "*A Max Dep",
            &[("*A", "Max", "1"), ("Max", "Dep", "1"), ("Dep", "*A", "1")],
        )),
    ];
    fixtures.extend([11, 13, 21].map(|count| {
        Fixture::new(
            &format!("Ft{count}Constraints"),
            &format!("Printed number of grammars for {count} constraints"),
            &many_constraints(count),
            vec![ft().with("", json!({"include_full_listing": false}))],
        )
    }));
    fixtures
}

// ── Batch MaxEnt ─────────────────────────────────────────────────────────────

fn maxent() -> Vec<Fixture> {
    vec![
        Fixture::raw(
            "MaxEntDenormal",
            "/x/'s loser gets Exp(-90), a Single denormal (SafeExp denormal handling)",
            vb6_bytes(
                "\t\t\tConstraint1\tConstraint2\n\t\t\tC1\tC2\nx\twin\t1\t\t\n\tlose\t\t3\t\n\
                 y\ta\t1\t\t1\n\tb\t\t\t2\n",
            ),
            vec![max_ent().with("", json!({"iterations": 3, "weight_min": 30.0}))],
        ),
        Fixture::new(
            "MaxEntVariation",
            "Eight constraints; categorical, variable and fractional frequencies; one form unattested",
            &content(
                "C1 C2 C3 C4 C5 C6 C7 C8",
                &[
                    (
                        "p",
                        &[("a", "1", "0 1 0 0 2 0 0 0"), ("b", "0", "1 0 0 1 0 0 0 0")],
                    ),
                    (
                        "q",
                        &[
                            ("c", "70", "0 0 1 0 0 1 0 0"),
                            ("d", "30", "0 0 0 3 0 0 1 0"),
                            ("e", "0", "2 0 0 0 0 0 0 1"),
                        ],
                    ),
                    (
                        "r",
                        &[
                            ("f", "0.25", "0 2 0 0 1 0 0 0"),
                            ("g", "0.75", "0 0 0 0 0 2 0 1"),
                        ],
                    ),
                    (
                        "s",
                        &[("h", "0", "1 0 0 0 0 0 0 0"), ("i", "0", "0 1 0 0 0 0 0 0")],
                    ),
                ],
            ),
            vec![
                max_ent(),
                max_ent().with("1000iter", json!({"iterations": 1000})),
                max_ent().with("decimals_blank", json!({"decimal_places": ""})),
                max_ent().with("small_max", json!({"weight_max": 0.5})),
                max_ent().with("negative_min", json!({"weight_min": -5.0})),
            ],
        ),
        Fixture::new(
            "MaxEntNegativeViolations",
            "Violations of one constraint are all negative (rewards): weights run away, then overflow",
            &content(
                "C1 C2",
                &[(
                    "x",
                    &[("a", "3", "-1 1"), ("b", "1", "0 2"), ("c", "0", "-2 0")],
                )],
            ),
            vec![max_ent().fails("runtime_error", "maxent_overflow")],
        ),
        Fixture::new(
            "MaxEntRoundsTwice",
            "A weight of 11.859498 prints as 11.860: rounded to 7 digits, then to 3 decimals",
            &content(
                "*Voice Max(V)",
                &[("in1", &[("out1a", "10", "1 0"), ("out1b", "0", "0 2")])],
            ),
            vec![max_ent()],
        ),
        Fixture::new(
            "MaxEntCancellingViolations",
            "Positive and negative violations cancel out in the first iteration: VB6 stops",
            &content(
                "C1 C2",
                &[(
                    "x",
                    &[("a", "3", "0 1"), ("b", "1", "2 0"), ("c", "0", "1 -1")],
                )],
            ),
            vec![max_ent().fails("dialog", "maxent_zero_expected_violations")],
        ),
        Fixture::new(
            "MaxEntNoWinnerViolations",
            "A constraint that only losers violate (observed violations 0)",
            &content(
                "C1 C2",
                &[(
                    "x",
                    &[("a", "1", "0 1"), ("b", "0", "1 0"), ("c", "0", "2 1")],
                )],
            ),
            vec![max_ent()],
        ),
        Fixture::new(
            "MaxEntUnderflow",
            "Harmonies too large for a Single: every score underflows",
            &content("C1 C2", &[("x", &[("a", "1", "9 0"), ("b", "0", "0 9")])]),
            vec![
                max_ent()
                    .with("", json!({"weight_min": 40.0}))
                    .fails("runtime_error", "maxent_division_by_zero"),
            ],
        ),
        Fixture::new(
            "MaxEntUnviolatedConstraint",
            "A constraint that no candidate violates stops VB6",
            &content(
                "C1 C2 C3",
                &[("x", &[("a", "1", "0 1 0"), ("b", "0", "1 0 0")])],
            ),
            vec![max_ent().fails("dialog", "maxent_zero_expected_violations")],
        ),
        Fixture::new(
            "MaxEntNoData",
            "All frequencies are zero: learning is refused",
            &content("C1 C2", &[("x", &[("a", "0", "0 1"), ("b", "0", "1 0")])]),
            vec![max_ent().fails("dialog", "maxent_no_data")],
        ),
    ]
}

// ── GLA and Noisy Harmonic Grammar ───────────────────────────────────────────

/// GLA schedule with next to no noise while learning, and steps so large that the noise of the
/// final test (about 2, whatever the schedule) can't reverse a learned ranking.
const NOISELESS_SCHEDULE: &str =
    "Trials\tPlastMark\tPlastFaith\tNoiseMark\tNoiseFaith\n1000\t20\t20\t.001\t.001\n";

fn learners() -> Vec<Fixture> {
    let sot = || Run::new(Algorithm::Gla).with("sot", json!({"framework": "stochastic_ot"}));
    let online_maxent = || {
        Run::new(Algorithm::Gla).with(
            "maxent",
            json!({"framework": "maxent", "initial_plasticity": 0.1, "final_plasticity": 0.001}),
        )
    };
    let nhg = || Run::new(Algorithm::Nhg);
    let duplicates = content(
        "*A Max",
        &[
            (
                "x",
                &[("a", "3", "0 1"), ("b", "2", "0 1"), ("c", "1", "1 0")],
            ),
            ("y", &[("d", "1", "0 1"), ("e", "0", "2 0")]),
        ],
    );
    let pair = content(
        "*A Max",
        &[
            ("x", &[("a", "1", "0 1"), ("b", "0", "1 0")]),
            ("y", &[("c", "1", "0 1"), ("d", "0", "2 0")]),
        ],
    );
    // One constraint does all the work, so the ranking is the same whatever the random draws.
    // The idle ones come first because the shipped VB6 program would otherwise move them along
    // (tasks/gla-binary-source-mismatch.md).
    let wide = content(
        "*VoicedObstruentCoda *NasalVoicelessStop Dep(vowel) *ComplexOnsetCluster Max(consonant)",
        &[
            (
                "banda",
                &[
                    ("bada", "1", "0 0 0 0 1"),
                    ("banda", "0", "0 0 0 20 0"),
                    ("bandad", "0", "0 0 0 10 0"),
                ],
            ),
            (
                "stra",
                &[
                    ("sta", "1", "0 0 0 0 1"),
                    ("satara", "0", "0 0 0 30 0"),
                    ("stra", "0", "0 0 0 20 0"),
                ],
            ),
        ],
    );
    let pair_of_one = content("*A Max", &[("x", &[("a", "1", "0 1"), ("b", "0", "1 0")])]);
    // Too little learning to close the a priori gap of 20.
    let short = json!({"trials": 250, "initial_plasticity": 0.01, "final_plasticity": 0.001});
    let with_changes = |base: &Value, changes: Value| {
        let mut merged = base.as_object().expect("an object").clone();
        merged.extend(changes.as_object().expect("an object").clone());
        Value::Object(merged)
    };
    let merged = |run: Run, name: &str| run.with(name, json!({"merge_duplicates": true}));
    vec![
        Fixture::new(
            "LearnerZeroPrediction",
            "An attested candidate that no ranking generates gets probability 0",
            // Max comes first because the shipped VB6 program would move it along with *A
            // (tasks/gla-binary-source-mismatch.md).
            &content("Max *A", &[("x", &[("a", "9", "1 0"), ("b", "1", "1 1")])]),
            vec![sot(), nhg()],
        ),
        Fixture::new(
            "LearnerDuplicates",
            "Candidates with the same violations, kept or merged, and one after the pair",
            &duplicates,
            vec![
                sot().side_files(&["*TabbedOutput.txt"]),
                merged(sot(), "sot_merged").side_files(&["*TabbedOutput.txt"]),
                online_maxent(),
                merged(online_maxent(), "maxent_merged"),
            ],
        ),
        Fixture::new(
            "LearnerFractions",
            "Exact proportions requested for fractional frequencies: refused, sampling instead",
            &content("*A Max", &[("x", &[("a", "0.75", "0 1"), ("b", "0.25", "1 0")])]),
            vec![
                sot().with("sot_exact", json!({"exact_proportions": true})),
                nhg().with("exact", json!({"exact_proportions": true})),
            ],
        ),
        Fixture::new(
            "LearnerWholeNumbers",
            "Exact proportions with whole-number frequencies",
            &content("*A Max", &[("x", &[("a", "3", "0 1"), ("b", "1", "1 0")])]),
            vec![
                sot().with("sot_exact", json!({"exact_proportions": true}))
                    .fails("runtime_error", "gla_exact_proportions"),
                nhg().with("exact", json!({"exact_proportions": true})),
            ],
        ),
        Fixture::new(
            "LearnerApriori",
            "Learning under an a priori ranking",
            &pair,
            vec![sot()],
        )
        .apriori(&apriori_table("*A Max", &[("*A", "Max", "1")])),
        Fixture::new(
            "LearnerForcedErrors",
            "The a priori ranking makes every trial the same error: exact history files",
            &pair_of_one,
            vec![
                sot()
                    .with("sot", with_changes(&short, json!({"history": true, "full_history": true})))
                    .side_files(&["*History.txt"])
                    .exact()
                    .skip("the shipped VB6 program updates ranking values differently (tasks/gla-binary-source-mismatch.md)"),
                online_maxent()
                    .with("maxent", with_changes(&short, json!({
                        "framework": "maxent", "history": true, "full_history": true, "candidate_history": true
                    })))
                    .side_files(&["*History.txt", "*HistoryOfCandidateProbabilities.txt"])
                    .exact(),
            ],
        )
        .apriori(&apriori_table("*A Max", &[("Max", "*A", "1")])),
        Fixture::new(
            "NhgForcedErrors",
            "Every trial is the same error: exact history files. Weights start at exp(0) = 1, so 100,000 \
             violations outweigh any noise",
            &content("*A Max", &[("x", &[("a", "1", "0 100000"), ("b", "0", "1 0")])]),
            vec![
                nhg()
                    .with("", json!({
                        "trials": 250, "initial_plasticity": 0.0000002, "final_plasticity": 0.0000001,
                        "nhg_exponential": true,
                        "history": true, "full_history": true,
                    }))
                    .side_files(&["*History.xls"])
                    // The shipped VB6's caution there lacks the word "frequency".
                    .ignore_sections(&["Testing the Grammar"])
                    .exact(),
            ],
        ),
        Fixture::new(
            "LearnerNoErrors",
            "The a priori ranking is right from the start: history files without changes",
            &pair_of_one,
            vec![
                sot()
                    .with("sot", with_changes(&short, json!({"history": true, "full_history": true})))
                    .side_files(&["*History.txt", "*TabbedOutput.txt"])
                    .exact(),
            ],
        )
        .apriori(&apriori_table("*A Max", &[("*A", "Max", "1")])),
        Fixture::new(
            "GlaCollateRuns",
            "Ten runs collected in CollateRuns.txt; the winner is bounded, so all runs are the same",
            &content("*A Max", &[("x", &[("a", "2.5", "0 1"), ("b", "0", "0 0")])]),
            vec![sot().with("collate_runs", json!({
                "trials": 500, "test_trials": 500, "multiple_runs": 10,
                // The same in Single (shipped VB6) and Double (its source): gla-binary-source-mismatch.
                "initial_plasticity": 0.1875, "final_plasticity": 0.1875,
            })).exact()],
        ),
        Fixture::new(
            "GlaSchedule",
            "A custom learning schedule with noise other than 2",
            &pair,
            vec![sot(), online_maxent()],
        )
        .schedule("Trials\tPlastMark\tPlastFaith\tNoiseMark\tNoiseFaith\n500\t20\t10\t5\t5\n1000\t.2\t.1\t.01\t.01\n"),
        Fixture::new(
            "NhgSchedule",
            "A custom learning schedule with NHG's three columns",
            // Many violations: NHG's fixed noise can then never reverse what is learned.
            &content(
                "*A Max",
                &[("x", &[("a", "1", "0 1"), ("b", "0", "20 0")]), ("y", &[("c", "1", "0 1"), ("d", "0", "30 0")])],
            ),
            vec![nhg()],
        )
        .schedule("Trials\tPlastMark\tPlastFaith\n500\t2\t1\n1000\t.2\t.1\n"),
        Fixture::new(
            "NhgWideTableaux",
            "NHG tableaux with long and short labels, normal and switched axes",
            &wide,
            vec![
                nhg().with("tableaux", json!({"include_tableaux": true})),
                nhg().with("tableaux_where_needed", json!({"include_tableaux": true, "axis_mode": "where_needed"})),
                nhg().with("tableaux_all", json!({"include_tableaux": true, "axis_mode": "all", "sort_candidates": false})),
            ],
        ),
        Fixture::new(
            "GlaWideTableaux",
            "GLA tableaux with long and short labels, normal and switched axes",
            &wide,
            vec![
                sot().with("sot_tableaux", json!({"include_tableaux": true})),
                sot().with("sot_tableaux_where_needed", json!({"include_tableaux": true, "axis_mode": "where_needed"})),
                sot().with("sot_tableaux_all", json!({"include_tableaux": true, "axis_mode": "all", "sort_candidates": false})),
            ],
        )
        .schedule(NOISELESS_SCHEDULE),
    ]
}
