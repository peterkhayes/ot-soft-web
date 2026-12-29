---
status: done
type: docs
priority: medium
depends_on: []
---

# Correct documentation errors found in the Dec 2026 review

Fix the docs where they misdescribe VB6. Where a doc describes Rust behavior that a fidelity task will change, fix it in that task instead.

## source/ALGORITHMS.md

- **FRed parameters.** `chkMostInformativeBasis` defaults unchecked (doc says True). `chkDetailedArguments` defaults checked (doc says False).
- **FRed filter.** Uninformative ERCs are silently dropped; unsatisfiable or duplicate ERCs *abort* FRed.
- **LFCD.** `NumberOfHelpers` is reset every stratum. Specificity also requires the inner constraint to be non-demotable, and is order-dependent.
- **BCD.** "None active → install all remaining" means remaining *non-demotable* constraints. The tie warning only fires for non-final strata.
- **RCD.** Failure leftovers get a pseudo-stratum. `CheckSubsetRelations` isn't mentioned.
- **GLA.**
  - Custom-schedule noise columns are ignored (σ fixed at 2).
  - SOT winner selection uses strict domination, not "best harmony".
  - A priori is enforced only at initialization.
  - "Exact proportions" is shuffled each pass, excludes custom schedules, and crashes in VB6.
  - Testing uses one noisy grammar per trial; 0 predictions → 0.001 in the log likelihood.
- **MaxEnt.**
  - The iteration default comes from the shared ini value (0 if unset), not 5.
  - The prior has no UI in VB6 2.7.
  - Observed violations and the slowing factor are computed once, in preliminaries.
- **NHG.**
  - Late noise is one Gaussian per constraint cell.
  - Noise SD 1.0/0.1 applies only to variant A.
  - Variant C's zero-cell noise is nullified unless negative weights are allowed.
  - Variant B's clamp also applies to B′.
  - "Enforce a priori rankings" hits `Stop`.
  - NHG schedules have 3 columns.
- **FT.** Step 1a is commented out in VB6. Losers are appended after winners. Mention the duplicate-violation prompt and the Single-precision factorial.

## source/INPUT_FORMAT.md

- A line of spaces is a data row, not blank.
- Abbreviation-row detection requires cells 1 and 2 to be non-empty.
- Frequencies are Single (decimals OK). Non-integer violations are rounded.
- A priori: any non-empty cell (including `0`) means domination. VB6 demotes directly; no ERCs are added.
- Arrays are sized dynamically; remove "max constraints ~1000".

## source/OUTPUTS.md

- File names are `<file>DraftOutput.txt` etc. Add `StringencyRelationsAmongContraintsFor<file>.txt`.
- Ranking mini-tableaux come from `Fred.bas:PrepareMiniTableaux` via `PrintTableaux`, not `PrintMiniTableaux.bas`. They include every constraint violated by *either* candidate.
- FTSum/CompactSum examples show `[out]` brackets; VB6 writes bare forms.
- History files log every trial. The GLA Hasse diagram has probability labels.
- MaxEnt TabbedOutput repeats the input on every row, without slashes. NHG tabbed output is weights followed by matchup rows.

## conformance/

- `conformance/CLAUDE.md`: HTML strategy is wrong; list the actual normalizations (tab→space, `¦`, tabbed-listing line, 5+-decimal rounding). Partly overlaps [harness-strict](harness-strict.md).
- `automation/README.md`:
  - "OTSoft 2.3+" → 2.7
  - "Restores default settings" (it never calls `restore_defaults`)
  - "auto-clicks OK" (it also clicks Yes/End/Abort, then fails the case)
  - say which settings file is deleted, and where

## Repo-level

- `web/CLAUDE.md`:
  - `NhgPanel.tsx`, `RcdPanel.tsx`, `MaxEntPanel.tsx` are listed twice
  - `make web-test-update` → `make web-test UPDATE=1`
  - `RunButton.tsx`, `RunnerProgressBar.tsx`, `axis-mode.test.tsx` are missing
- `rust/CLAUDE.md`: add `rng.rs` and `schedule.rs`.
- `INSTALLATION.md`: update commands after infra tasks (rust-toolchain.toml, `make web-install`). Keep terse.
- `README.md`: human-authored. Agents fix only typos; report other issues to the user instead of editing.
- Agent-facing docs (CLAUDE.md files, `.claude/commands/`, `INSTALLATION.md`): keep terse. No AI disclaimers anywhere in this repo.
