---
status: open
type: feature
priority: low
depends_on: [gla-learning-fidelity]
---

# GLA: initial-ranking options and Gaussian prior as VB6 implements them

## Description

- VB6 reads a per-constraint mu and sigma, plus initial weights, from `ModelParameters.txt`, and forces FullyCustomized initial rankings when the prior is on (`boersma.frm:1178`). Rust reinterprets this as one global sigma with mu = 0 (the `GlaOptions` doc comment even says "per-constraint sigma").
- VB6 initial-ranking options (separate Markedness/Faithfulness values, FullyCustomized from file, previous run's values) are not ported.

Port VB6's behavior. If the global-sigma variant is worth keeping, treat it under the [vb6-extra-options](done/vb6-extra-options.md) policy.

## Acceptance Criteria

- [ ] Initial-ranking options ported
- [ ] Prior reads per-constraint mu/sigma like VB6
