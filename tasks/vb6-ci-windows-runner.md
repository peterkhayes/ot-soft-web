---
status: open
type: testing
priority: high
depends_on: [automation-hardening]
---

# Run VB6 OTSoft on GitHub Actions Windows runners

Goal: golden-file collection without the Windows laptop. Fully automated, no local tokens/hardware. Pairs with synthetic-corpus (bulk cases) and seeded-rng (FullHistory runs).

## Plan
- Prototype workflow `.github/workflows/vb6-goldens.yml` (`workflow_dispatch`, inputs: manifest filter regex, manifest file).
- `runs-on: windows-latest` (has an interactive desktop session; pywinauto works).
- Steps: checkout → fetch OTSoft (zip from brucehayes.org/otsoft/OTSoft2.5.zip or a pinned copy in the repo/release asset; check which version matches `source/vb6`) → unpack → register any OCX/DLL deps (`regsvr32 /s`) → `pip install -r conformance/automation/requirements.txt` → run `conformance/automation/run_tests.py` against the manifest → upload goldens as an artifact (optionally a second job opens a commit/PR with them).
- VB6 runtime (msvbvm60.dll) ships with Windows; verify.

## Unknowns to resolve in the prototype
- Does the installer need an interactive/admin step, or can the exe run from the unzipped folder?
- Which OCX controls does OTSoft need (check `source/vb6/Otsoft.vbp` `Object=` lines)? Are they redistributable / present on the runner?
- GUI-automation stability on hosted runners (screen resolution, focus, MsgBox timing); add retries.
- Where VB6 writes outputs and `OTSoftRememberUserChoices.txt` (`gSafePlaceToWriteTo`, e.g. `c:\windows\temp`) on the runner.
- Is the result bit-identical to the laptop's goldens? Run existing manifest cases and diff against `conformance/golden/`.

## Acceptance Criteria
- [ ] Workflow collects the existing Tiny/Ilokano goldens byte-identically to the committed ones
- [ ] Documented in `conformance/automation/README.md`; `/conformance` command offers it
