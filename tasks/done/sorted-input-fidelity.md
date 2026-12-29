---
status: done
type: bug
priority: low
depends_on: [winner-rival-model, vb6-exchange-sort]
---

# Sorted input file fidelity

## Description

`output/sorted_input.rs` is a literal port of `PrintTableaux.bas:SaveSortedInputFile` (865) with `SetUpSortedArrays`, `SortTheConstraints` (146) and `SortTheCandidates` (199).

- **Winner position.** Winner/rival view from `winners.rs`: the VB6 winner (max frequency) is printed first, all other candidates are rivals in original order.
- **Sort order.** `vb6::sort::exchange_sort_by` for both constraints (by stratum) and rivals (lexicographic violations).
- **Frequencies.** VB6 doesn't move rival frequencies when it swaps candidates (`xxx fix me`, line ~236). Reproduced: each rival slot keeps the frequency of the original rival in that slot (`FrequencyPlacement::Vb6Literal`). `FrequencyPlacement::FollowCandidate` exists only for the web tableau display (`format_sorted_tableau_for_display`), which re-parses the text and would otherwise get the wrong winner.
- **Number padding.** Numbers use `print_single`/`print_long`: `" 1 "`, `" 2.5 "`, `" .5 "`; zero is a blank cell.
- **`mnuSortCandidatesByHarmony`.** `SortedInputOptions::sort_candidates`; `format_sorted_input_file` takes it, the RCD panel passes the web "sort by harmony" setting.

## Acceptance Criteria

- [x] Unit tests with exact text (ties, fractional frequencies, non-ASCII, non-first winner)
- [ ] Sorted.txt golden collected and matched: tracked in [golden-files](../golden-files.md) (no conformance runner support for Sorted.txt yet)
