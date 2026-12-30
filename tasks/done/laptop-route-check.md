---
status: superseded
type: testing
priority: low
depends_on: []
---

# Verify the laptop collection route

Superseded (2026-12-30): goldens are collected on GitHub Actions ([vb6-ci-windows-runner](vb6-ci-windows-runner.md)). Reopen if the laptop is used again.

The rewritten `server.py` (event streaming, `/file`, `/abort`, hard timeout) and `remote_run.sh` (deadline, evidence download) were never run: the laptop was offline. Only needed if the laptop stays in use; GitHub Actions is the default route.

- On the laptop: `git pull`, `pip install -r conformance/automation/requirements.txt` (adds Pillow), restart `start_server.bat`.
- From the Mac: `remote_run.sh --filter 'rcd_defaults$'`, then a case that fails (e.g. remove a dialog rule) to check evidence download.
- Note: the laptop may resolve VB6's settings folder differently from CI (non-admin `c:\windows\temp`); check the log line "Settings written to".

## Acceptance Criteria

- [ ] One passing and one failing case run end to end from the Mac
