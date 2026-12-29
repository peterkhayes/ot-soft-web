---
status: open
type: bug
priority: medium
depends_on: [winner-rival-model]
---

# "Status of proposed constraints": reproduce VB6 necessity logic and its bug

## Description

- **Mass deletion.** VB6 (`Main.frm:6010-6024`) first checks whether zeroing the unnecessary constraints leaves a winner and rival identical; if so, mass deletion is impossible. Rust `check_mass_deletion` (`rcd.rs:653`) only reruns RCD, which succeeds when identical pairs exist. Fixture: C1,C2; winner `0 0`, loser `1 1`. VB6 says "NOT work en masse"; Rust says "still work".
- **Faithfulness gating.** VB6 labels a constraint "included to show Faithfulness violations" only if `FaithfulnessConstraint(name)` is true (`Main.frm:6033`). Rust `is_violated_by_winner` (`rcd.rs:2318`) ignores this. Fixture: markedness *A,*B,*C; winner `1 0 0`, loser `0 1 1`.
- **VB6 bug at `Main.frm:5974` (reproduce it).** With a priori rankings on, VB6 writes `TrulyNeeded(OuterConstraintIndex)`, which is index 0 because that variable is never set in this loop. Only constraints caught by the identical-pair shortcut become Necessary, and mass deletion then always fails with ≥2 deletable constraints. Combined with the mass-deletion fix, this reproduces the golden exactly. Then **remove the `ignore_sections` entry** on `TinyIllustrativeFile_rcd_apriori`.

## Acceptance Criteria

- [ ] `TinyIllustrativeFile_rcd_apriori` passes with no `ignore_sections`
- [ ] Both fixtures above match VB6
