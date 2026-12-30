---
status: superseded
type: testing
priority: low
depends_on: []
---

# Run VB6 OTSoft in a local Windows 11 ARM VM (fallback)

Superseded (2026-12-30): goldens are collected on GitHub Actions ([vb6-ci-windows-runner](vb6-ci-windows-runner.md)).

Not needed for collection: the CI route works ([vb6-ci-windows-runner](done/vb6-ci-windows-runner.md)). Only for running OTSoft by hand.

- UTM (free) or Parallels on the Mac; Microsoft Windows 11 ARM image (unactivated works, watermark only).
- Windows on ARM emulates x86, which covers 32-bit VB6 apps.
- Existing pywinauto automation + `server.py`/`remote_run.sh` should work unchanged (VM reachable from the host).
- Mostly user-side setup; agent work: document setup in `conformance/automation/README.md`, verify goldens are byte-identical to the laptop's (x86 emulation could differ in float last bits).

## Acceptance Criteria
- [ ] Setup documented; existing goldens reproduced byte-identically
