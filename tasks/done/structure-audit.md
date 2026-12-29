---
status: done
type: infra
priority: medium
depends_on: []
---

# Audit module/file structure

Goal: code lives where a newcomer would look, and module boundaries help VB6 fidelity rather than fight it.

## Known smells
- Rust mixes computation and output formatting. `rcd.rs` (~2.5k lines) has 12 `format*` fns; `lib.rs` (meant as thin WASM-export layer) has 15; every algorithm module formats its own output.
- VB6 has shared printers (`PrintTableaux.bas`, `PrintMiniTableaux.bas`, `s.bas` string/number helpers). Several fidelity tasks need one shared tableau printer + VB6 number formatting (`Print #` Single padding, `Str()`, `Format()`), not per-module copies: classical-failure-path, fred-output-fidelity, gla-output-literal, nhg-output-literal, maxent-fidelity.
- Shared VB6-emulation helpers have no home: exchange sort (vb6-exchange-sort), `Val`/`CLng` (parser-values), `Rnd` (seeded-rng). Proposal: `rust/src/vb6/` (`sort.rs`, `num.rs` for Val/CLng/Str/Format, `rnd.rs`).
- `rcd.rs` also holds code shared by BCD/LFCD (winner logic, necessity, FRed options).
- Web: `App.tsx` defines `ExpandableSection`, `Header`, `Footer` inline.
- Long positional arg lists (e.g. `gla.rs` `update_ranking_values`, 12 args) → options structs.

## Approach
- Propose target layout first (in this file), then move code in rote commits (no behavior change; conformance + unit tests green before/after).
- Prefer mirroring VB6 module boundaries where the VB6 module is a shared utility (printing, formatting, numeric/string helpers). Algorithm modules stay per-algorithm.
- Do this before the big output-port tasks so they land in the right place.

## Acceptance Criteria
- [x] Target layout written down here and in `rust/CLAUDE.md` / `web/CLAUDE.md`
- [x] Formatting separated from algorithms; shared VB6 printer/number helpers in one place
- [x] `rust/src/vb6/` (or equivalent) exists and is used by the sort/Val/Rnd tasks
- `vb6::num::format_single` prints Singles Rust-style (`0.5`); VB6 `Str`/`Print #` gives `.5`/` .5` and E-notation at extremes. Port VB6 number formatting into `vb6/num.rs` as part of the shared-printer work.

## Target layout

```
rust/src/
  lib.rs            wasm-bindgen exports only (run_*/format_* delegating to modules below)
  options.rs        wasm-bindgen option types (NhgOptions, GlaOptions, MaxEntOptions, FtOptions, FredOptions, AxisMode) + schedule/apriori helpers
  log.rs            ot_log! macro, thread-local log buffer, clear_log/get_log
  vb6/              VB6-emulation helpers: num.rs (Val/CLng/Single), sort.rs (exchange sort); future rnd.rs
  tableau.rs winners.rs apriori.rs     core model (winners.rs = computation only)
  classical.rs      shared by RCD/BCD/LFCD: RCDResult, necessity, FRed options, mini-tableau and diagnostic computation, sorted indices
  rcd.rs bcd.rs lfcd.rs fred.rs factorial_typology.rs maxent.rs nhg.rs gla.rs     algorithms (computation only)
  learning/         schedule.rs, exemplars.rs, likelihood.rs, rng.rs (shared GLA/NHG support)
  output/           all report formatting; each file names the VB6 module it mirrors
    classical_text.rs classical_html.rs classical_notes.rs (cautionary note, constraint-set problem, stringency report)
    fred.rs factorial_typology.rs maxent.rs nhg.rs gla.rs hasse.rs sorted_input.rs
```
Formatting stays as `impl Result { ... }` blocks inside `output/` (no behavior change); fields touched by formatters become `pub(crate)`.
No single shared tableau printer emerged: text/HTML classical tableaux are the only users of the PrintTableaux logic; FT/GLA/NHG/MaxEnt print different layouts. Left for the output-port tasks.

## Outcome
- Done as laid out above. Mini-tableau and diagnostic formatters live inside `output/classical_text.rs` / `classical_html.rs` (no separate files).
- Long parameter lists replaced by small structs: `UpdateRule`/`Mismatch` (gla.rs), `StratumInputs` (bcd.rs), `FaithfulnessContext` (lfcd.rs), `ClassicalReportOptions` (output/mod.rs).
- Web: `ExpandableSection`, `Header`, `Footer`, `TableauAnalysisPanel` moved out of `App.tsx` into `components/`.
- Still open for the output-port tasks: a shared tableau printer (PrintTableaux.bas) and VB6 `Str`/`Print #`/`Format` number formatting in `vb6/num.rs`; `vb6/rnd.rs`.
