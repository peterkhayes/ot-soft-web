---
status: superseded
type: testing
priority: low
depends_on: [seeded-rng]
---

> **Status (Dec 2026):** fallback plan. Prefer exact replay via [seeded-rng](seeded-rng.md). Use this approach only for cases that replay can't cover (e.g. if seed recovery fails, or for long runs). Before collecting the GLA probability data below, apply the GLA fidelity fixes ([gla-statistics-fidelity](gla-statistics-fidelity.md), [gla-learning-fidelity](gla-learning-fidelity.md)). The Rust variance tables below predate those fixes.

# Statistical conformance for nondeterministic algorithms

Superseded (2026-12-30): was the fallback for [seeded-rng](seeded-rng.md), whose spike succeeded. Reopen if VB6 conformance is wanted for NHG or GLA-MaxEnt.

## Summary

Validate that GLA (SOT + MaxEnt) and NHG produce results equivalent to VB6 OTSoft, despite nondeterminism. Uses two strategies depending on the input data.

## Strategies

### 1. Ordering conformance (categorical inputs)

For inputs without frequency data (or where the grammar is categorical), the algorithms converge perfectly — all winners get probability ~1.0. The meaningful output is the **constraint ordering** (ranking values sorted), not the exact values.

**Approach:**
- Run the algorithm once
- Sort constraints by final ranking value / weight (descending)
- Assert the ordering matches a golden ordering captured from VB6
- **Escape hatch:** some constraint pairs may be very close in value and swap between runs. The test case can declare specific pairs `(X, Y)` that are allowed to appear in either order. These should be identified by examining VB6 output and the variance data.
- Ignore predicted probabilities entirely

**Golden data format (JSON):**
```json
{
  "algorithm": "gla_sot",
  "input_file": "IlokanoHiatusResolution.txt",
  "params": { ... },
  "expected_ordering": ["Max", "*VV", "Id(lo)", "*Nonhigh glide", "Dep(h)", "Dep(+cons)", "Max-stem", "Dep", "Id(hi)", "Id(syl)"],
  "allowed_swaps": [["Dep(h)", "Dep(+cons)"], ["Dep(h)", "Max-stem"], ["Dep(+cons)", "Max-stem"]]
}
```

**Test inputs:** TinyIllustrativeFile, IlokanoHiatusResolution

### 2. Probability conformance (stochastic inputs)

For inputs with frequency data where the grammar is genuinely stochastic, the predicted probabilities are the meaningful output.

**Approach:**
- Run the algorithm N times (e.g. 50)
- For each candidate with nonzero observed frequency, collect predicted probability across runs
- Compare mean predicted probability against VB6 golden mean
- Tolerance: means should be within some threshold (to be determined from VB6 data)

**Golden data format (JSON):**
```json
{
  "algorithm": "gla_sot",
  "input_file": "AnttilaFinnishGenitivePlurals.txt",
  "params": { ... },
  "vb6_runs": 100,
  "candidate_probs": {
    "/naapuri/ -> n\\a'a.pu.r\\e`i.den": { "mean": 0.31, "stddev": 0.015 },
    "/naapuri/ -> n\\a'a.pu.ri.en": { "mean": 0.69, "stddev": 0.015 },
    ...
  }
}
```

**Test inputs:** AnttilaFinnishGenitivePlurals

## VB6 data collection

### Ordering conformance
- Run each algorithm once on VB6 with default params
- Record the constraint ordering from the "sorted" output section
- Identify allowed swaps by running a few more times and noting which pairs swap

### Probability conformance
- Extend the pywinauto automation to run N times (add `run_count` to manifest)
- After each run, copy output with a unique suffix
- Parse predicted probabilities from each output file (Python script)
- Aggregate into the JSON golden format above

## Implementation

### Rust side
- `conformance/statistical/` — golden JSON files
- New test functions in `rust/tests/conformance.rs` (or a new `rust/tests/statistical_conformance.rs`)
- Ordering comparison helper: sort by value, check against golden order, allow declared swaps
- Probability comparison helper: run N times, compute means, compare against golden means

### Automation side
- Add `gla_sot`, `gla_maxent`, `nhg` algorithm support to `otsoft_driver.py`
- Add `run_count` field to manifest schema
- Add Python parser to extract constraint values and predicted probabilities from output text
- Add aggregation script to produce golden JSON from N output files

## Variance data (from Rust, 20 runs)

### Anttila — GLA-SOT predicted probabilities (variable forms only)
| Form | Mean | StdDev |
|------|------|--------|
| naapuri (eiden) | 0.308 | 0.012 |
| maailma (oiden) | 0.604 | 0.017 |
| korjaamo (oiden) | 0.192 | 0.014 |
| ministeri (eiden) | 0.310 | 0.017 |
| Aleksanteri (eiden) | 0.310 | 0.017 |
| koordinaatisto (ojen) | 0.812 | 0.014 |

### Anttila — NHG predicted probabilities (variable forms only)
| Form | Mean | StdDev |
|------|------|--------|
| naapuri (eiden) | 0.294 | 0.053 |
| maailma (oiden) | 0.652 | 0.180 |
| korjaamo (oiden) | 0.151 | 0.056 |

NHG has ~3-10x more variance than GLA-SOT on the same input. Tolerance must be set per-algorithm.

## Scope

- `conformance/statistical/` — new directory for golden data
- `conformance/automation/` — extend for multi-run collection and parsing
- `rust/tests/` — new statistical conformance test file
- `conformance/manifest.json` — optionally extend schema, or use a separate manifest
