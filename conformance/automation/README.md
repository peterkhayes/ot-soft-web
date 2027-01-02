# OTSoft Conformance Test Automation

Drives VB6 OTSoft 2.7 on Windows to collect golden output files for conformance testing. Each manifest case runs in a fresh OTSoft process; failures leave evidence (screenshot, window dump, crash events) instead of hanging.

## Running

### A. GitHub Actions (default)

The `vb6-goldens` workflow (`.github/workflows/vb6-goldens.yml`) runs on a hosted Windows runner. It downloads `OTSoft2.7.exe` from brucehayes.org and checks its SHA-256.

```sh
gh workflow run vb6-goldens.yml [-f filter=REGEX] [-f manifest=PATH] [-f sweep_seed=N -f sweep_count=M]
gh run list --workflow vb6-goldens.yml --limit 1   # find the run id
gh run watch <id>
gh run download <id> -n vb6-run -D <scratch dir>
```

Artifact `vb6-run` contains:

- `events.jsonl`: progress events
- `<case id>/`: evidence for each failed case
- `golden/`: copy of `conformance/golden/` after the run
- `sweep/`: inputs, manifest and goldens of a random sweep, if one was requested
- `golden.patch`, `golden-diff-stat.txt`: diff against the committed goldens

Nothing is committed automatically; copy wanted files from `golden/` into `conformance/golden/`.

### B. Windows laptop

On Windows (interactive desktop session):

```powershell
cd conformance\automation
pip install -r requirements.txt
python server.py --otsoft-path "C:\path\to\OTSoft.exe" [--port 8377] [--max-run-seconds 3600]
```

From the Mac, with `remote.conf` (`SSH_HOST`, `SERVER_PORT`, `AUTH_TOKEN`):

```sh
./remote_run.sh [--filter REGEX] [--manifest PATH] [--no-cleanup] [--verbose]
```

Run mode streams events, prints dialogs and case results, and mirrors `screenshot.png` / `windows.json` of failed cases to `runs/<run_id>/<case_id>/`.

| Flag | Effect |
|------|--------|
| `--deadline SECONDS` | Stop watching after N seconds (default 1500) |
| `--abort-on-deadline` | Also kill the server-side run at the deadline |
| `--events [RUN_ID]` | Print all events of a run (default: latest) |
| `--log [RUN_ID]` | Tail of the run's `stdout.log` |
| `--abort` | Kill the current run's process tree |
| `--status`, `--results` | Server status / last run summary |
| `--reload` | `git pull` and restart the server |

Exit codes (run mode): 0 all ok, 1 a case failed, 2 run did not start, 3 deadline exceeded, 4 server unreachable for over 60 s.

Server endpoints (Bearer token): `GET /status`, `/results`, `/events?run=&since=`, `/file?run=&path=`, `/log?run=&tail=`; `POST /run`, `/abort`, `/reload`. Runs write to `conformance/automation/runs/<timestamp>/`.

### Directly

```powershell
python run_tests.py --otsoft-path "C:\path\to\OTSoft.exe" [--manifest PATH] [--filter REGEX] [--run-dir DIR] [--no-cleanup] [-v]
```

Exit codes: 0 all ok, 1 a case failed, 2 setup error.

## How it works

- **Fresh process per case.** VB6 keeps static state across runs, so each case deletes `FilesFor<name>`, writes settings, and launches `OTSoft.exe <input file>`.
- **Settings.** `OTSoftRememberUserChoices.txt` is rendered from `baseline_settings.txt` (OTSoft 2.5's shipped file, with tableau axes switched to `never` to match the committed goldens) plus per-case overrides (`settings_file.py`). It is written where VB6 reads it (`FindSafePlace`: first non-empty of `c:\windows\temp`, `c:\winnt\temp`, `d:\`, `c:\`, else the exe folder) and also next to the exe. `OTSoftAuxiliarySoftwareLocations.txt` is installed next to the exe if missing (VB6 otherwise shows a MsgBox).
- **Remaining options** (a priori, algorithm variant, FRed, MaxEnt boxes, ...) are set through the GUI by `otsoft_driver.py` (pywinauto).
- **Monitoring.** `supervisor.py` / `win32_watch.py` watch the process by PID with raw Win32 calls that never block on a hung target: dialogs (class `#32770`), crash and Windows Error Reporting UI, exit codes, `IsHungAppWindow`. Dialogs are answered per the case's `dialogs` rules; an unscripted dialog fails the case.
- **Completion** = UI responsive, the run button enabled again, and a fresh, size-stable output file. For learner and MaxEnt, whose results come from a separate form, completion is that form unloading.
- **Collection.** The main output goes to `golden_file`; `side_files` and `dialogs.txt` go to `<golden dir>/<case id>/`.

### CaseStatus

| Status | Meaning |
|--------|---------|
| `ok` | Finished and collected |
| `dialog` | Unscripted MsgBox appeared |
| `runtime_error` | VB6 "Run-time error" box |
| `crash` | NTSTATUS exit code or WER UI |
| `exited` | OTSoft exited on its own (e.g. VB6 `End`) |
| `hang` | Timed out with an unresponsive UI thread |
| `timeout` | Timed out with a responsive UI |
| `missing_output` | Main output (or a requested side file) not written |
| `stale_output` | Output older than the case start |
| `driver_error` | Automation bug or GUI mismatch |

### Evidence

Failed cases get `<run dir>/<case id>/`: `screenshot.png`, `windows.json` (every window's text), `app_events.txt` (recent Windows application errors), `info.json` (case, status, detail, dialogs), and `outputs/` (fresh VB6 output files).

### events.jsonl

One JSON object per line with `t` and `type`: `run_start`, `case_start`, `step` (prepare, launch, run, collect), `dialog` (title, text, button, scripted), `case_end` (status, detail, duration, evidence, collected), `run_end` (counts, exit_code, optional `aborted`).

## Manifest fields (automation only)

These extend the schema in `conformance/CLAUDE.md`; unknown fields are rejected.

- `dialogs`: list of `{match, button, record}`. `match` is a case-insensitive regex on title + text, `button` the caption to click, `record` (default true) saves the text to `dialogs.txt`.
- `side_files`: globs over fresh files in `FilesFor<name>`, copied to `<golden dir>/<case id>/`. A glob matching nothing fails the case.
- `settings`: raw settings-file key to value, applied last.
- `timeout`: seconds to wait for the run.
- `schedule_file`: copied to `<name>CustomLearningSchedule.txt`, and the form's menu item is checked.
- `expected_error`: `{vb6_status, rust_code}`. The case passes only if VB6 ends with that `CaseStatus`; status and detail become the golden file.

`DEFAULT_DIALOG_RULES` (in `manifest_runner.py`) answers dialogs shown on every normal run without recording them: currently the leftover debugging MsgBox on batch MaxEnt runs.

### Algorithms

- `gla`: `framework` (`stochastic_ot` | `maxent`), `trials`, `initial_plasticity`, `final_plasticity`, `test_trials`, `history`, `full_history`, `candidate_history`, plus settings-backed booleans. `multiple_runs` (10, 100 or 1000) uses the "Multiple runs" menu; `CollateRuns.txt` is then the golden file.
- `nhg`: same numeric params, `history`, `full_history`, and `nhg_*` booleans.
- Param to settings-key mappings: `BOOL_PARAM_KEYS` and `NUMBER_PARAM_KEYS` in `settings_file.py`.
- `maxent` needs `params.iterations`. `decimal_places` is supported (blank behaves like 0 in VB6).
- Unreachable in VB6 2.7, so the driver fails the case: BCD `specific` (menu item hidden) and the MaxEnt prior (`use_prior`).

`smoke_manifest.json` is a small `gla`/`nhg` manifest for checking the automation (use with `--manifest`).

## UI tour

`ui_tour.py` (workflow `vb6-ui-tour.yml`: `gh workflow run vb6-ui-tour.yml`) screenshots VB6 OTSoft's windows, menus and MsgBoxes through the main flows; `make web-tour` does the same in the web UI. `make ui-compare` (`ui_compare.py`) pairs the two by shot name into one self-contained HTML page, `runs/ui-compare.html` (VB6 tour: the latest successful run, or `VB6=<dir>`). After a VB6 tour, copy its `menus-*.txt` to `web/tests/flows/vb6-menus/` (menu check).

## Tests

`make automation-test` runs unit tests for the pure parts (settings rendering, manifest validation, file collection, event handling).

## Troubleshooting

Read the failed case's `screenshot.png`, `windows.json` and `info.json` first; they usually show the dialog or state that stopped the run. Then `app_events.txt` for crashes, and `--no-cleanup` to inspect VB6's `FilesFor<name>` folder.
