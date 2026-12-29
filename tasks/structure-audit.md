---
status: open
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
- [ ] Target layout written down here and in `rust/CLAUDE.md` / `web/CLAUDE.md`
- [ ] Formatting separated from algorithms; shared VB6 printer/number helpers in one place
- [ ] `rust/src/vb6/` (or equivalent) exists and is used by the sort/Val/Rnd tasks
- `vb6::num::format_single` prints Singles Rust-style (`0.5`); VB6 `Str`/`Print #` gives `.5`/` .5` and E-notation at extremes. Port VB6 number formatting into `vb6/num.rs` as part of the shared-printer work.
