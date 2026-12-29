---
status: done
type: bug
priority: high
depends_on: [parser-values]
---

# Port VB6's winner/rival model (DeduceWinners + CheckSubsetRelations)

## Description

This is the largest architectural divergence found in the Dec 2026 review, and the cause of the failing `anttila_rcd_defaults` conformance case.

**VB6** (`Main.frm:4448` `DeduceWinnersFromFrequencies`):

- The winner is the *highest-frequency* candidate (first one on ties).
- If every candidate has frequency 0, the winner is candidate 1.
- **Every** other candidate is a rival, including ones with frequency > 0.
- A multiple-winner "Cautionary Note" section is printed (`Main.frm:5513`), and `CheckChoiceOfAlgorithm` warns about it.

**Rust** uses "first candidate with frequency > 0" as the winner, drops other positive-frequency candidates entirely, and skips all-zero forms. This logic is scattered: `rcd.rs:263/272/2054`, `bcd.rs:33/48`, `lfcd.rs:44`, `fred.rs:636`, diagnostics, mini-tableaux, and `sorted_input.rs:100` (assumes winner at index 0).

**Missing check:** `CheckSubsetRelations` (`Main.frm:5654-5746`, called at `:5335` after RCD/BCD/LFCD). When any rival has ≤ the winner's violations on every constraint (identical or harmonically bounding):

- VB6 prints "There's a problem with the constraint set…" and `GoTo SkipHooeyPoint`, which skips the Result, Tableaux, necessity and FRed sections.
- It always writes `StringencyRelationsAmongContraintsFor<file>.txt`.

Anttila `avantgardisti` (rows 48–49) triggers it.

Anttila also has 9 multi-winner forms, 3 all-zero forms and 5 forms where a later candidate's frequency is higher, so it is a good test case.

## Approach

Build a VB6-style winner/rivals view once (a `WinnerRivalView` alongside `Tableau`) via a literal port of `DeduceWinners`. Use it in every classical module. Port `CheckSubsetRelations` + the Stringency file + the Cautionary Note.

## Acceptance Criteria

- [x] `anttila_rcd_defaults` passes (remove its `skip` in the manifest)
- [x] No module re-derives winners with a `frequency > 0` predicate
- [x] Multi-winner, all-zero, and max-frequency-not-first fixtures pass vs VB6
