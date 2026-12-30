---
status: superseded
type: testing
priority: low
depends_on: []
---

# Run VB6 OTSoft under Wine on macOS (exploratory)

Superseded (2026-12-30): goldens are collected on GitHub Actions ([vb6-ci-windows-runner](vb6-ci-windows-runner.md)).

- CrossOver or Homebrew Wine; `winetricks vb6run` + any OCX controls OTSoft needs. Apple Silicon goes through Rosetta 2.
- Fine for running OTSoft by hand (e.g. spot-checking behavior while porting).
- pywinauto does not work under Wine, so automated collection would need another driver (e.g. command-line/`Command()` entry points, xdotool-style input, or a VB6 build that runs a manifest headlessly).
- Risk: Wine's math/runtime may differ subtly from Windows (formatting, `Rnd`, x87 vs SSE floats). Don't use Wine-produced goldens until a sample matches Windows byte-for-byte.

## Acceptance Criteria
- [ ] OTSoft runs under Wine; documented
- [ ] Decision recorded on whether Wine goldens are trustworthy (byte-compare vs Windows goldens)
