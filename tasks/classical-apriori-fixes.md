---
status: open
type: bug
priority: medium
depends_on: [winner-rival-model]
---

# A priori rankings in RCD, LFCD and FRed

## Description

- **RCD early exit.** Rust exits when no informative pairs remain (`rcd.rs:2200`) and dumps all unranked constraints into one stratum, ignoring a priori rankings. VB6 keeps looping (a literal `StillInformative` matrix with 3-case termination), so a priori demotions still split strata. Fixture: A,B,C with a priori B>>C; winner `0 1 0`, loser `1 0 0`. VB6 gives {A},{B},{C}; Rust gives {A},{B,C}. `run_rcd_with_winner_indices` (used by factorial typology) has the same flaw.
- **FRed options drop a priori.** `apply_fred_options` (`rcd.rs:248`) reruns `run_fred_verbose` without a priori rankings when MIB or details is on, so RCD + a priori + MIB loses the a priori ERCs. (The Hasse path passes them.)
- **LFCD with a priori.** In VB6, the A Priori output section (`Main.frm:5601`), the a priori ERCs in FRed (`Fred.bas:162`) and the buggy necessity path depend only on whether the menu item is checked, not on the algorithm. Rust's "LFCD omits A Priori section / FRed apriori (VB6 behaviour)" is probably a misreading. The `lfcd_apriori` golden shows none of these effects, so a priori was likely inactive when it was captured: LFCD unchecks the menu if `<file>APriori.txt` can't be read. **Recollect** with a priori rankings that change the LFCD ranking (e.g. Max>>*Coda), then align Rust.
- **`AdjustAPrioriRankings`.** VB6 only uses `_Up` at initialization (see GLA task); check classical paths for `_Down` use without VB6's 0.0001 tolerance.

## Acceptance Criteria

- [ ] Fixtures above match VB6; `lfcd_apriori` recollected
