# Conformance Tests

Manage conformance tests that compare Rust output against VB6 OTSoft golden files. Read `conformance/CLAUDE.md` for full documentation on the conformance test system.

Ask the user what they'd like to do:

---

## Option A — Run conformance tests

Run `make conformance-test` and report results. If any tests fail, analyze the diff output and suggest fixes.

---

## Option B — Collect golden files from VB6

Ask whether to collect **all** cases or filter by regex (e.g. `"rcd_defaults$"`), and which manifest if not the default.

Default route: GitHub Actions on a hosted Windows runner.

1. `gh workflow run vb6-goldens.yml [-f filter=REGEX] [-f manifest=PATH]` (the workflow runs from the pushed branch; push first).
2. Find the run id (`gh run list --workflow vb6-goldens.yml --limit 1`), then `gh run watch <id>`.
3. `gh run download <id> -n vb6-run -D <scratch dir>`.
4. Inspect `golden-diff-stat.txt` and `events.jsonl`. For each failed case, read `<case id>/screenshot.png` (view with the Read tool), `windows.json`, `info.json`.
5. Copy wanted goldens from the artifact's `golden/` into `conformance/golden/` and commit.
6. `make conformance-test` to verify; report new failures and next steps.

Alternative: the Windows laptop. Run `./conformance/automation/remote_run.sh [--filter REGEX]` (failed-case evidence, including `screenshot.png`, is mirrored to `conformance/automation/runs/<run_id>/`), then `git pull` and verify as above. If the server is unreachable, try `--status`, or `--reload` after a git pull on the Windows side.

---

## Option C — Add a new test case

Walk the user through adding a new conformance test case:

1. Ask which **algorithm** (`rcd`, `bcd`, `lfcd`, `maxent`, `factorial_typology`) and **input file**.
2. Ask about algorithm-specific parameters (refer to `conformance/CLAUDE.md` for the params schema).
3. Ask whether this is a **text** or **html** format test.
4. Choose a descriptive **case ID** following the convention: `{InputFileName}_{algorithm}_{variant}`.
5. Determine the **golden file path**: `conformance/golden/real/{InputFileName}/{algorithm}_{variant}.{txt|htm}`.
6. Input from Bruce or published research: add the entry to `conformance/manifest.real.json`. Input we make up: add a fixture to `rust/examples/gen_corpus/fixtures.rs` and run `make corpus`.
7. Check if `rust/tests/conformance.rs` has a match arm for this algorithm/format combination. If not, add one.
8. Remind the user to collect the golden file (Option B) and then run tests (Option A).

---

## Option D — Review test status

1. Read `conformance/manifest.real.json` and `manifest.synthetic.json` and summarize:
   - Total cases, how many have golden files, how many are skipped (and why).
   - Group by algorithm and input file.
2. Run `make conformance-test` and report pass/fail/skip counts.
3. Highlight any cases with `"skip"` set and suggest whether the skip reason is still valid.

---

## Option E — Update or fix a test case

Ask which test case to modify. Common operations:

- **Skip/unskip** a case: set or remove the `"skip"` field in `manifest.real.json` (synthetic cases: change the generator).
- **Update params**: modify algorithm parameters for a case.
- **Re-collect a golden file**: trigger targeted collection with `--filter`.
- **Investigate a failure**: run the Rust algorithm for the failing case, compare against the golden file, and analyze the diff.
