---
status: in-progress
type: testing
priority: high
depends_on: []
---

# One-time private check on Bruce's published data

Run real datasets through VB6 and Rust, fix what differs, commit none of the data. Importing the data for good is a separate, blocked task: [public-data](public-data.md) (URLs, contents, quirks, questions for Bruce).

Why: committed cases use only 3 real inputs. Synthetic inputs share our assumptions; real files may not.

## Rules

This repo is **public**, and so are its Actions artifacts. Permission for the data is unresolved.

- Keep data, conversions, manifests, goldens and reports in `conformance/private/` (gitignored). Never `git add -f`. Check `git status` before each commit.
- Do not run the data through this repo's `vb6-goldens` workflow, not even by downloading it at run time.
- No dataset content in commits, task files, issues or CI logs: no forms, constraint sets or output excerpts. Naming the dataset is fine.
- Reproduce each bug with a small invented input, added as a fixture (`rust/examples/gen_corpus/fixtures.rs`). Collect that golden with the normal workflow.

## Scope

First, the deterministic sets (rcd, bcd, lfcd, factorial_typology, and maxent where there are frequencies):

1. Vowel harmony seminar: 31 tableau sheets, `.xls`
2. Hayes 2004 Acquisition: 4 `.xls`
3. Hayes & White 2015 Saltation: `InputFileForLargerGrammar.txt`

Then, if those go well: Zuraw & Hayes 2017 Hungarian (maxent), Tommo So (maxent). Hopkins (up to 932 candidates per input) is a stress test.

Optional: the NHG supplements (Hayes 2017; Hayes & Kaplan 2023) include OTSoft 2.5/2.6 outputs, so Rust can be compared statistically without running VB6. Versions differ from 2.7: treat a mismatch as a lead, not a bug.

## Steps

1. **Download and convert.** VB6 can't read `.xls`: export each sheet as tab-delimited text, CRLF, Windows-1252, original cell text. Keep the originals. Don't "fix" odd cells: they are the point. Factorial typology can be very slow with many constraints; set `timeout` or leave such cases out, and list them.
2. **Write `conformance/private/manifest.json`**, with inputs and goldens in the same folder and paths relative to the repo root (so they work on both machines). Schema: `conformance/CLAUDE.md`. Vary report options as `sweep_run` in `rust/examples/gen_corpus/main.rs` does.
3. **Rust only.** Look for errors, panics, slowness and misread inputs. Cases without a golden are skipped *before Rust runs*, so write placeholder golden files first; every case then "mismatches", and Rust errors show in the log. Compare with the known results in public-data.md (which sheets rank or fail).

   ```sh
   CONFORMANCE_MANIFEST=conformance/private/manifest.json make conformance-test
   ```

   `CONFORMANCE_MANIFEST` is an environment variable, not a make argument. Delete the placeholders afterwards.
4. **VB6, on the user's Windows laptop** (`conformance/automation/README.md`, section B). Untested recently: ask the user to turn it on and start `server.py`, then try one committed case. Copy `conformance/private/` over with `scp`, not git, then:

   ```sh
   cd conformance/automation && ./remote_run.sh --manifest conformance/private/manifest.json
   ```

   Copy the goldens back with `scp`. If the laptop can't be used, ask the user before creating a private GitHub repo for this.
5. **Compare** with the step 3 command plus `REQUIRE_GOLDEN=1`. A VB6 crash or unscripted dialog is a result too: see `CaseStatus` in the automation README and the policy in `TASKS.md`.
6. **Fix** Rust per `source/vb6`, one invented fixture per bug. If the exe and source disagree, add it to [gla-binary-source-mismatch](gla-binary-source-mismatch.md). File anything ambiguous as a task.

## Acceptance Criteria

- [x] The three deterministic sets run through Rust, and errors explained
- [ ] The same cases compared with VB6 2.7
- [ ] Each difference fixed with an invented fixture, or filed as a task
- [ ] Summary added here: datasets, cases run, matches, bugs found, cases left out and why
- [ ] No third-party data in git history

## Progress

Steps 1-3 done (2026-12-30): 36 inputs (31 seminar, 4 Acquisition, 1 Saltation), 146 cases (RCD, BCD, LFCD, FT; MaxEnt for the 2 inputs with several winners). No Rust errors or panics. Data, manifest and inputs are only on the Mac, in `conformance/private/`. Next: step 4.

- Pass/fail matches the list in public-data.md except two sheets that fail here:
  - FinnishKiparskyPajusalu/Main: scratch cells below the tableau are read as extra candidates of the last input. `Main.frm` reads them the same way; confirm with VB6.
  - Warlpiri/McCarthyOldNewMarkedness: for inputs with no marked winner, VB6's rule takes the first candidate.
- Not converted: Lango/Sheet2 and Moba/Sheet2 (not tableaux: no constraint header).
- Cells are written raw. Excel's own text export would quote cells containing `"`; not tested.
- Saltation FT (13 constraints) runs without the full listing, tableaux and FRed: with them the report has 12 million lines. Other FT cases have a 300 or 900 s `timeout`; reports reach 313,000 lines.
- Read all final RCD rankings (and the BCD, LFCD ones for Acquisition, Saltation and failing sheets) for plausibility. One oddity: LFCD on both Korean files gives the RCD grammar. VB6 passes `mAbbrev()` as LFCD's constraint names (`Main.frm:5301`), and `Id (asp)` lacks the `id(` prefix, so nothing counts as Faithfulness. Without the space, LFCD ranks them low as intended. Rust copies this; confirm with VB6, and add the no-space variants as private cases.
- MaxEnt: at 20,000 iterations, FinnishRingenHeinamaki weights match an independent fit within 0.002. The 100 used in the cases are far from converged, as expected.
