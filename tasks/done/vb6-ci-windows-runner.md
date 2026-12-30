---
status: done
type: testing
priority: high
depends_on: [automation-hardening]
---

# Run VB6 OTSoft on GitHub Actions Windows runners

`.github/workflows/vb6-goldens.yml` (`workflow_dispatch`; inputs `filter`, `manifest`). Usage in `conformance/automation/README.md` and `/conformance`.

## Findings

- `windows-latest` (Server 2025) has an interactive desktop; pywinauto and screenshots work. Use 32-bit Python (OTSoft is 32-bit).
- `OTSoft2.7.exe` from brucehayes.org runs from any folder, with no installer, OCX or registration. SHA-256 pinned in the workflow. The VB6 runtime is present.
- VB6 needs `OTSoftAuxiliarySoftwareLocations.txt` next to the exe (else a startup MsgBox); the automation installs OTSoft 2.5's copy.
- Settings land in `c:\windows\temp` on the runner.
- All 34 manifest cases collect in ~2.5s each. Output is byte-identical to the laptop goldens except the date line, the FT machine path and line endings (the laptop goldens were committed with LF; CI output is CRLF). The conformance runner normalizes all three.

## Acceptance Criteria

- [x] Workflow collects the existing Tiny/Ilokano goldens identically (modulo normalized lines)
- [x] Documented in `conformance/automation/README.md`; `/conformance` command offers it
