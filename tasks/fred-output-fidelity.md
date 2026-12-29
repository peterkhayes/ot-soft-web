---
status: open
type: bug
priority: low
depends_on: [winner-rival-model, error-handling]
---

# FRed / mini-tableaux / misc classical output fidelity

## Description

- **Minimal pairs.**
  - VB6 stores up to 4 arguments (`< 5`), prints up to `<=5` (the 5th reads a zeroed slot), and the reverse loop has no limit, so 6+ arguments crash it.
  - Rust stores 5.
  - Reproduce the 4/5 quirk; turn the crash into an `OtError` (see [error-handling](error-handling.md)).
- **Per-argument mini-tableaux.** Rust's text output omits the ones VB6 prints (`PrintMiniTableaux.Main`).
- **Missing messages:**
  - FRed: "None of the constraints prefers a loser, so no ranking is possible or necessary."
  - Mini-tableaux: "No such tableaux could be created…"
  - FRed duplicate/unsatisfiable warnings (`Fred.bas` ~200).
- **BCD specific edge case.** If every active faithfulness constraint is Subsetted, VB6 gets `RFCount = 0`, ranks nothing and fails. Rust (`bcd.rs` `rankable_faith.is_empty()`) ranks the leftovers.
- **BCD tie warning.** In VB6 this is only a MsgBox, shown when `mUpperTieFlag` is set (never for a tie in the final stratum). Rust writes a "Caution" paragraph into the output and includes final-stratum ties. Move it to a UI warning.
- **HowIRanked log.**
  - The message text differs.
  - Rust includes the necessity/mass-deletion reruns and FRed lines.
  - VB6 `RCD.bas` has no `Option Explicit`, so `mNumberOfConstraints` is implicitly 0 and `mFaithfulness` stays all-False (`RCD.bas:83`). VB6 therefore lists every constraint as "Markedness still unranked". Reproduce this.
- **FRed static state.** VB6's `Static CheckSet` and `mFailureFlag` are never reset per session. Not reproduced, by design (collect goldens in fresh sessions). Note it in docs.

## Acceptance Criteria

- [ ] Fixtures (6+ minimal pairs; no loser-preferrers; all pairs with 2+ W's; BCD-specific identical faith columns) match VB6 or return the mapped error
