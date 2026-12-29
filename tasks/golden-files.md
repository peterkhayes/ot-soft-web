---
status: open
type: testing
priority: high
depends_on: [automation-hardening, vb6-extra-options]
---

# Collect remaining VB6 golden files

(Merges the earlier "Collect golden files for BasicRCD_FT and Anttila" task. No BasicRCD_FT example exists.)

## Description

As of Dec 2026, `make conformance-test` runs 27 cases, skips 16 for missing goldens, and fails 1 (`anttila_rcd_defaults`; see [winner-rival-model](done/winner-rival-model.md)). No case has an explicit `skip` field any more.

Collect these with the hardened automation, in fresh OTSoft sessions:

| Case | Notes |
|---|---|
| `ilokano_maxent_defaults` | |
| `anttila_rcd_no_fred`, `anttila_rcd_mib` | Expect the "problem with the constraint set" output |
| `anttila_bcd_defaults`, `anttila_lfcd_defaults`, `anttila_lfcd_mib` | |
| `anttila_maxent_defaults` | |
| `anttila_ft_defaults`, `anttila_ft_full_listing` | 11 constraints → tests VB6's `3.99168E+07` factorial formatting |
| `TinyIllustrativeFile_lfcd_apriori` (recollect) | Current golden likely captured with a priori inactive ([classical-apriori-fixes](classical-apriori-fixes.md)) |

Dropped (not collectable, per [vb6-extra-options](done/vb6-extra-options.md)): the `*_maxent_prior`, `*_maxent_sigma10`, `ilokano_bcd_specific` and `anttila_bcd_specific` cases.

## Acceptance Criteria

- [ ] All listed goldens collected
- [ ] `REQUIRE_GOLDEN=1 make conformance-test` reports no missing files
