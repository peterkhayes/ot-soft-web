---
status: done
type: testing
priority: high
depends_on: []
---

# Harden the Windows VB6 automation for bulk collection

Goldens were unreliable and failures invisible (Mac side hung; dialogs, crashes and `End` exits went undetected). Rewritten in `conformance/automation/` (see its README).

## Done

- Fresh OTSoft process per case; killed after every case.
- Settings: `OTSoftRememberUserChoices.txt` rendered from `baseline_settings.txt` (OTSoft 2.5's shipped file, axes `never`) plus case params/`settings`, written where VB6's `FindSafePlace` reads it and next to the exe.
- Supervisor (`supervisor.py`, `win32_watch.py`): watches by PID for `#32770` dialogs, WER/crash UI, NTSTATUS and `End` exits, hung UI; one `CaseStatus` per case; evidence dir (screenshot, window texts, crash events, outputs).
- Dialog scripting (`dialogs` in the manifest), recorded to `<golden dir>/<case id>/dialogs.txt`. Default rule for the batch MaxEnt debug MsgBox.
- Side files (`side_files` globs). Stale/missing output detection by mtime. Completion = UI responsive + button enabled + size-stable fresh output; learner forms: form unloaded.
- GLA (SOT, online MaxEnt), NHG with history/full history; MaxEnt `decimal_places` (blank = 0 in VB6, confirmed).
- Server streams `events.jsonl`; `remote_run.sh` has deadlines and fetches evidence.
- `make automation-test` (pure-logic unit tests, also in CI).

## Findings

- `mnuSpecificBCD` can't be exposed through the settings file (not persisted); BCD `specific` stays uncollectable.
- GLA/NHG/batch MaxEnt run synchronously on the UI thread and unload their form on success.
- Shipped settings default to `Switch axes ... all`; committed goldens used `never`.
