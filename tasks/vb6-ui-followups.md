---
status: open
type: fidelity
priority: medium
depends_on: []
---

# VB6-style UI: follow-ups

Gaps left by the port of the VB6 windows (web/src/forms). Each needs engine support or a VB6 check.

## Engine
- GLA/NHG custom schedules: VB6 never resets the stage count, so re-running in one session appends the stages again. The total-frequency count (`mTotalFrequency`) also carries over between runs.
- Exact proportions: VB6 writes the rounded trial count back into the box (and saves it), and a non-integer frequency unchecks the option. The engine returns neither the count nor that event.
- Batch MaxEnt: VB6 also writes TabbedOutput.txt and MostRecentWeights.txt; the engine does not produce them.
- GLA multiple runs: VB6 shows each run's own `GLAReportProgress`; `GlaMultipleRunsRunner` runs whole runs per chunk, so the window shows only "Completed run # N / total".
- `gla_model_parameters_template(_, true)` adds a Mu/Sigma header VB6 never writes (web/src/forms/gla/run.ts works around it). Fix in Rust or document why.

## Check against VB6
- NHG Options ▸ Resolve ties: `Let mnuResolveTiesBySkipping = False` assigns the Menu's default property, assumed to be `Enabled`. Confirm this.
- NHG ▸ "Specify separate initial weights…" OK also checks the GLA window's separate-values item and shows its label, in VB6. Not reproduced.
- GLA multiple runs: VB6 writes per-run `FilesFor<i><name>` folders; the web writes only CollateRuns.txt.
