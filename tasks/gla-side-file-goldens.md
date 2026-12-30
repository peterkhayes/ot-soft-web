---
status: open
type: testing
priority: low
depends_on: [gla-binary-source-mismatch]
---

# VB6 goldens for GLA history files and CollateRuns

`*History.txt`, `*FullHistory.txt` and `CollateRuns.txt` are transcribed from the source and never compared with VB6.

- The history files hold random draws. Replay the run with its recovered seed (`make gla-seed-recovery`), which needs the exe/source question settled first.
- CollateRuns needs automation for a multiple run (`conformance/automation/otsoft_driver.py`).

## Acceptance Criteria

- [ ] Number format, sign slots and trailing tabs of all three files checked against VB6
