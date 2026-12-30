---
status: done
type: testing
priority: low
depends_on: []
---

# VB6 goldens for GLA history files and CollateRuns

`*History.txt`, `*FullHistory.txt` and `CollateRuns.txt` are transcribed from the source and never compared with VB6.

- The history files hold random draws. Replay the run with its recovered seed (`make gla-seed-recovery`), which needs the exe/source question settled first.
- CollateRuns needs automation for a multiple run (`conformance/automation/otsoft_driver.py`).

## Acceptance Criteria

- [x] Number format, sign slots and trailing tabs of all three files checked against VB6

## Result

No seed recovery needed: the fixtures `LearnerForcedErrors`, `LearnerNoErrors`, `NhgForcedErrors` and `GlaCollateRuns` have the same outcome for any seed, so files compare exactly. Also covers NHG history files and the candidate probability history. All match, except Stochastic OT trials with errors (skipped: [gla-binary-source-mismatch](../gla-binary-source-mismatch.md)); so the source's change columns in FullHistory, and their sign slots, remain unchecked.

Rust bugs fixed: pairwise ranking table not centered; empty table columns zero wide instead of one; NHG rounded weight times violations to `Single`.
