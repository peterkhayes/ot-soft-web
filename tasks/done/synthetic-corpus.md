---
status: done
type: testing
priority: high
depends_on: []
---

# Synthetic conformance corpus

## Description

Real research data from Bruce is better, but synthetic inputs can cover the risky branches now. Run them through VB6 via [automation-hardening](automation-hardening.md) to get goldens.

## Outcome (Dec 2026)

Built as `rust/examples/gen_corpus/`; how it works: `conformance/CLAUDE.md`. Two sweeps (seeds 101 and 102, 300 tableaux, 5 algorithms each) turned up one Rust bug, `Format` rounding twice; all cases match after the fix. A third (seed 103, 100 tableaux) found nothing new. Putting 9 earlier bugs back one at a time: 8 were caught, and `FaithfulnessNames` was added for the ninth. The lists below are the original plan, not an inventory.

## Generator

- A Rust binary (`rust/src/bin/gen_corpus.rs` or a small workspace crate) run via a `make corpus` target.
- Writes VB6-style files to `examples/synthetic/`: **CRLF line endings, Windows-1252 encoding**.
- Emits manifest entries (a separate `conformance/manifest.synthetic.json` keeps the hand-written manifest readable).
- Seeded and reproducible. Two layers: a *content* generator (tableaux) and a *format* mutator (layout quirks), so parser cases don't multiply with algorithm cases.

## Hand-written fixtures (from the review)

**Parser** (bullets of [parser-layout-encoding](parser-layout-encoding.md), now unit-tested only): blank/trailing-tab constraint names, short abbreviation row, short/empty-candidate rows, input-only line, extra violation columns, line of spaces, untrimmed names, Windows-1252 + CR/CRLF, a priori header mismatch and `0` cells

**Classical**
- identical rival; harmonically bounding rival
- frequencies 3,5,0 and 5,5,0; all-zero form; 0.4/0.6
- redundant C1,C2 (mass deletion)
- markedness-only, winner violates an unnecessary constraint
- a priori B>>C resolved at stratum 1; Tiny + a priori + MIB; LFCD with Max>>*Coda
- 3-way cycle failing at stratum ≥2, diagnostics on/off
- 6+ minimal pairs
- two faithfulness constraints with identical columns (BCD specific)
- rival order [1,0],[1,0],[0,0]
- no loser-preferrers; all pairs with 2+ W's
- non-ASCII/IPA names

**FT**
- candidate 1 harmonically bounded
- the T-order ordering case
- single-derivable forms
- duplicate profiles (answer Yes and No)
- 11, 13 and 21 constraints
- a priori with `0`/`x` cells; cyclic a priori
- a single form (zero implications)

**Parser**
- blank middle name; 1–2 trailing header tabs
- short, long and blank-middle abbreviation rows; no abbreviation row
- input-only row; empty candidate; candidate before any input
- frequencies `0.5 1.0 -1 2abc` and blank
- violations `1.0 1.5 2.5 1,000 -2 x ␠3␠`
- extra violation columns; whitespace-only line; `␠Max`
- Excel-quoted cells; duplicate inputs; CR/LF/CRLF; Windows-1252 IPA; UTF-8 BOM

**MaxEnt** (exact goldens)
- 2–8 constraints, violations 0–3 and some negative
- categorical, variable and fractional frequencies; zero-total inputs
- a constraint no winner violates
- harmonies large enough to underflow f32
- min weight < 0, small max
- each at 1, 2, 5, 10, 100, 1000 iterations with decimal places blank; always collect `HistoryOfWeights`

**GLA/NHG**
- zero-prediction fixture (tiny attested variant)
- tie fixtures (never-violated constraints)
- fractional frequencies
- a priori chain with gap 0.1
- custom schedule with noise ≠ 2
- 3-column NHG schedule

## Random layer

A few hundred small tableaux (2–6 constraints, 2–5 candidates, violations 0–3), seeded. Run through RCD/BCD/LFCD/FT/MaxEnt.

## Acceptance Criteria

- [x] `make corpus` regenerates byte-identical files
- [x] Manifest entries produced; collected on Windows; failures fixed
- [x] Supersedes [edge-case-examples](edge-case-examples.md)
