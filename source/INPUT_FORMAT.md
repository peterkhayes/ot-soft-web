# OTSoft Input File Format

This document describes the input file format accepted by OTSoft, based on the VB6 source code in `vb6/Main.frm`.

## Supported File Types

| Extension | Format | Notes |
|-----------|--------|-------|
| `.txt` | Tab-delimited text | Primary format, described below |
| `.xlsx` | Modern Excel | Read via Excel COM automation |
| `.xls` | Legacy Excel | **Not supported** (must convert to `.xlsx`) |
| `.in` | Traditional Ranker format | **No longer supported** (as of March 2026; was legacy format from earlier software) |

## Tab-Delimited Text Format

The primary input format is a tab-delimited text file. Empty lines are skipped; a line containing only spaces is a data row, not blank.

### Structure

```
[Constraint Names]     [tab]  [tab]  [tab]  Con1Name  [tab]  Con2Name  [tab]  ...
[Abbreviations]        [tab]  [tab]  [tab]  Con1Abbr  [tab]  Con2Abbr  [tab]  ...
/input1/  [tab]  cand1  [tab]  freq  [tab]  viol1  [tab]  viol2  [tab]  ...
          [tab]  cand2  [tab]  freq  [tab]  viol1  [tab]  viol2  [tab]  ...
/input2/  [tab]  cand3  [tab]  freq  [tab]  viol1  [tab]  viol2  [tab]  ...
          [tab]  cand4  [tab]  freq  [tab]  viol1  [tab]  viol2  [tab]  ...
```

### Row Details

#### Row 1: Constraint Names (required)

- Columns 1-3 are ignored (can contain anything, typically left blank or used for labels)
- Column 4 onward: full constraint names, one per column
- The number of constraints is determined by this row

#### Row 2: Constraint Abbreviations (optional)

- Same column layout as Row 1
- If omitted, constraint names are used as abbreviations
- **Auto-detection**: Row 2 is treated as data (no abbreviation row) only if cells 1 and 2 are non-empty and cells 4+ are all integers or empty. Otherwise it is treated as abbreviations.
- Missing abbreviations at the end of the row are filled in by copying constraint names

#### Data Rows (Row 3+, or Row 2 if no abbreviation row)

| Column | Content | Notes |
|--------|---------|-------|
| 1 | Input form (e.g., `/tat/`) | Only present on the first candidate row for each input. Blank for subsequent candidates of the same input. |
| 2 | Candidate output (e.g., `ta`) | The surface form |
| 3 | Frequency | Numeric value (stored as Single, so decimals are allowed). For categorical algorithms (RCD, BCD, LFCD), the highest-frequency candidate per input becomes the winner. For probabilistic algorithms, frequencies are used as training proportions. |
| 4+ | Violation counts | Violation counts for each constraint (may be negative). Non-integer values are rounded. Missing values default to 0. |

### Example

From `TinyIllustrativeFile.txt`:

```
			*No Onset	*Coda	Max(t)	Dep(?)
			*NoOns	*Coda	Max	Dep
a	?a	1				1
	a		1
tat	ta	1			1
	tat			1
at	?a	1			1	1
	?at			1		1
	a		1		1
	at		1	1
```

This defines:
- 4 constraints: `*No Onset`, `*Coda`, `Max(t)`, `Dep(?)`
- 3 input forms: `a`, `tat`, `at`
- Input `a` has 2 candidates, `tat` has 2, `at` has 4
- Candidate `?a` for input `a` has frequency 1, making it the winner

### Winner Determination

For categorical algorithms (RCD, BCD, LFCD), the winner for each input is determined by:
1. The candidate with the highest frequency value
2. If multiple candidates share the highest frequency, the first one encountered is used

For probabilistic algorithms (GLA, MaxEnt, NHG), all candidates and their frequencies are used directly as training data proportions.

## Structural Descriptions (Removed)

Structural descriptions were a feature that allowed cells to contain formal constraint specifications instead of numeric violation counts. **As of March 2026, this feature has been removed from VB6 OTSoft.** The code has been commented out with the note: "I am bailing on structural descriptions. I never use them, it's easy to do the same task in Excel, and it makes it hard to make the abbreviation line optional."

## Abbreviation Row Auto-Detection

The parser checks whether row 2 contains violation data or constraint abbreviations. It does this by requiring cells 1 and 2 of row 2 to be non-empty and examining cells 4+: if they are all integers (including negative integers) or empty, the row is treated as data (no abbreviation row). Otherwise it is treated as abbreviations. The values in the second row are trimmed before this check.

## Negative Violations

Violation counts may be negative integers. The `IsAnInteger` function strips a leading `-` before checking that all remaining characters are digits.

## A Priori Rankings

A priori constraint rankings can be specified in a separate file. The system supports:

- **Template generation**: `PrintOutTemplateForAPrioriRankings()` creates a blank ranking template
- **Table format**: A matrix file where rows and columns are constraints, and cells indicate dominance relationships
- **Integration**: VB6 demotes the dominated constraints directly during ranking; no ERCs are added for a priori rankings

The a priori ranking file format is a tab-delimited table:
- Row/column headers are constraint abbreviations
- Any non-empty cell (including `0`) means the row constraint dominates the column constraint
- A blank cell means no a priori relationship

## Constants and Limits

From `Module1.bas`:

| Constant | Value | Meaning |
|----------|-------|---------|
| Max rivals | ~1000 | Array dimension for rivals per input |
| Max forms | ~1000 | Array dimension for input forms |

Constraint arrays are sized dynamically from the input; there is no fixed constraint limit.