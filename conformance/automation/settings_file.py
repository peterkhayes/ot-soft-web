"""
Control VB6 OTSoft's settings file (OTSoftRememberUserChoices.txt).

VB6 reads this file at startup (Main.frm `ReadOTSoftIni`) and sets the
corresponding checkboxes and option buttons, exactly as if the user had
clicked them. Writing it before each launch gives every case a known,
declarative starting state, so options the driver doesn't touch can't leak
between cases.

Where VB6 looks (Main.frm `FindSafePlace`): the first of c:\\windows\\temp,
c:\\winnt\\temp, d:\\, c:\\ whose `Dir("<dir>\\*.*")` is non-empty becomes
`gSafePlaceToWriteTo`; if listing fails it falls back to App.Path. If the file
is missing there, VB6 copies it from App.Path (and shows a "Caution" MsgBox if
that is missing too). We therefore write it to both places.

The format is pairs of lines: a key line, then a value line. VB6 matches keys
with `Trim(LCase(line))`, so matching here is also case- and space-insensitive.

Everything except `install_settings` is pure and runs on any OS.
"""

import os
from collections.abc import Callable, Mapping
from decimal import Decimal

SETTINGS_FILENAME = "OTSoftRememberUserChoices.txt"

# The settings file shipped with OTSoft 2.5 (brucehayes.org/otsoft/OTSoft2.5.zip),
# i.e. the distribution defaults. Cases override individual keys.
BASELINE_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "baseline_settings.txt")

# Key lines, spelled as VB6 writes them.
KEY_FILE_NAME = "Last file read:  Name  (e.g. French)"
KEY_FILE_SUFFIX = "Last file read:  suffix (.txt/.in)"
KEY_FILE_PATH = "Last file read:  path (e.g. c:\\program files\\otsoft\\)"
KEY_ALGORITHM = "last ranking algorithm used (constraint demotion/low faith/gla):"
KEY_DIAGNOSTICS = "Diagnostics if ranking fails (yes/no):"
KEY_FRED = "Ranking argumentation(yes/no):"
KEY_MIB = "Use Most Informative Basis (yes/no):"
KEY_DETAILS = "Show details of argumentation (yes/no):"
KEY_MINI_TABLEAUX = "Include illustrative minitableaux (yes/no):"
KEY_FT_RANKINGS = "Include rankings in factorial typology printout (yes/no):"
KEY_WORD_PROCESSOR = "Word processor for examining results (pcwrite/internal/custom):"

# Manifest boolean params that map directly onto a yes/no settings key.
BOOL_PARAM_KEYS: dict[str, str] = {
    "include_fred": KEY_FRED,
    "use_mib": KEY_MIB,
    "show_details": KEY_DETAILS,
    "include_mini_tableaux": KEY_MINI_TABLEAUX,
    "diagnostics": KEY_DIAGNOSTICS,
    "include_full_listing": KEY_FT_RANKINGS,
    "ft_summary": "Include summary file for factorial typology (yes/no):",
    "ft_compact": "Compact file for factorial typology, collapsing neutralized outputs (yes/no):",
    "sort_candidates": "sort candidates in tableaux by harmony",
    # GLA / NHG
    "include_tableaux": "Include Tableaux in GLA Output (yes/no)",
    "exact_proportions": "Input forms to GLA in exact proportion to their frequency (yes/no)",
    "magri": "Use the Magri update rule",
    "nhg_noise_candidates": "For NHG, add noise to candidates",
    "nhg_negative_weights": "For NHG, negative weights ok",
    "nhg_noise_by_cell": "For NHG, apply noise to cells, not constraints",
    "nhg_noise_zero_cells": "For NHG, apply noise to cells without violations",
    "nhg_noise_after_multiplication": "For NHG, apply noise after multiplication by violations",
    "nhg_exponential": "Exponential NHG",
    "resolve_ties_by_skipping": "resolve ties by dropping the trial",
}

KEY_FT_TABLEAUX = "Include tableaux in factorial typology printout (yes/no):"

# Boolean params whose settings key depends on the algorithm (overrides BOOL_PARAM_KEYS).
ALGORITHM_BOOL_PARAM_KEYS: dict[str, dict[str, str]] = {
    "factorial_typology": {"include_tableaux": KEY_FT_TABLEAUX},
}

# `axis_mode` param -> value of KEY_AXES (the "Options for crowded tableaux" buttons).
KEY_AXES = "Switch axes for all crowded tableaux (all/where needed/never):"
AXIS_MODES: dict[str, str] = {"all": "all", "where_needed": "where needed", "never": "never"}

# Manifest numeric params (GLA / NHG) that map onto a settings key. VB6 reads
# these with `Input #`, so plain decimal text works.
NUMBER_PARAM_KEYS: dict[str, str] = {
    "trials": "Times to go through forms",
    "initial_plasticity": "Initial plasticity",
    "final_plasticity": "Final plasticity",
    "test_trials": "Number of times to test grammar",
    "report_every": "Frequency at which learning state should be reported",
}

# Value of KEY_ALGORITHM per manifest algorithm. VB6 recognizes only these three
# values (anything else leaves the design-time option button selected).
ALGORITHM_SETTING: dict[str, str] = {
    "rcd": "Constraint demotion",
    "bcd": "Constraint demotion",
    "lfcd": "Constraint demotion",
    "factorial_typology": "Constraint demotion",
    "maxent": "Maximum entropy",
    "gla": "Constraint demotion",
    "nhg": "Noisy harmonic grammar",
}

# Settings every case gets regardless of the manifest: never hand results to
# an external program.
FIXED_SETTINGS: dict[str, str] = {
    KEY_WORD_PROCESSOR: "internal",
}

# MaxEnt cases: "Times to go through forms" seeds the batch MaxEnt iterations
# box (MyMaxEnt.frm Form_Load). A distinctive value lets the driver find that
# box among the others, which show 0, 50 and 3; the driver then sets it.
MAXENT_ITERATIONS_SENTINEL = "987654"

# VB6 FindSafePlace probe order (App.Path is the final fallback).
SAFE_PLACE_CANDIDATES = ("c:\\windows\\temp", "c:\\winnt\\temp", "d:\\", "c:\\")


def _norm_key(line: str) -> str:
    return line.strip().lower()


def yes_no(value: bool) -> str:
    return "yes" if value else "no"


def plain_number(value) -> str:
    """A number as a user would type it: `1e-07` becomes `0.0000001`."""
    return format(Decimal(str(value)), "f") if isinstance(value, float) else str(value)


def settings_for_case(case: Mapping, input_path: str) -> dict[str, str]:
    """
    Settings-file overrides for one manifest case (pure).

    Order of precedence (later wins): fixed settings, the input file, the
    algorithm, boolean params, then the case's raw `settings` mapping.
    """
    algorithm = case["algorithm"]
    if algorithm not in ALGORITHM_SETTING:
        raise ValueError(f"unknown algorithm {algorithm!r}")

    directory, filename = os.path.split(input_path)
    stem, suffix = os.path.splitext(filename)
    overrides: dict[str, str] = dict(FIXED_SETTINGS)
    overrides[KEY_FILE_NAME] = stem
    overrides[KEY_FILE_SUFFIX] = suffix.lower()
    overrides[KEY_FILE_PATH] = directory.rstrip("\\/") + "\\"
    overrides[KEY_ALGORITHM] = ALGORITHM_SETTING[algorithm]
    if algorithm == "maxent":
        overrides[NUMBER_PARAM_KEYS["trials"]] = MAXENT_ITERATIONS_SENTINEL

    params = case.get("params") or {}
    bool_keys = BOOL_PARAM_KEYS | ALGORITHM_BOOL_PARAM_KEYS.get(algorithm, {})
    for param, key in bool_keys.items():
        if param in params:
            overrides[key] = yes_no(bool(params[param]))
    for param, key in NUMBER_PARAM_KEYS.items():
        if param in params:
            overrides[key] = plain_number(params[param])

    if "axis_mode" in params:
        overrides[KEY_AXES] = AXIS_MODES[params["axis_mode"]]

    for key, value in (case.get("settings") or {}).items():
        overrides[key] = str(value)
    return overrides


def render_settings(baseline: str, overrides: Mapping[str, str]) -> str:
    """
    Apply overrides to a settings file's text (pure).

    A key present in the baseline has the line after it replaced; a missing
    key is appended with its value. Line endings are CRLF, as VB6 writes them.
    """
    lines = baseline.replace("\r\n", "\n").split("\n")
    if lines and lines[-1] == "":
        lines.pop()
    pending = {_norm_key(k): (k, v) for k, v in overrides.items()}

    out: list[str] = []
    i = 0
    while i < len(lines):
        line = lines[i]
        out.append(line)
        hit = pending.pop(_norm_key(line), None)
        if hit is not None:
            out.append(hit[1])
            i += 2  # skip the baseline's value line
            continue
        i += 1
    for key, value in pending.values():
        out.extend([key, value])
    return "\r\n".join(out) + "\r\n"


def resolve_safe_place(
    app_dir: str,
    *,
    listdir: Callable[[str], list[str]] = os.listdir,
) -> str:
    """Emulate VB6 FindSafePlace: the directory VB6 will read settings from."""
    for candidate in SAFE_PLACE_CANDIDATES:
        try:
            if listdir(candidate):
                return candidate
        except FileNotFoundError:
            continue
        except OSError:
            # VB6's Dir raises here, and its error handler falls back to App.Path.
            return app_dir
    return app_dir


def install_settings(text: str, app_dir: str) -> list[str]:
    """
    Write the settings file where VB6 will read it. Returns the paths written.

    Raises OSError if the safe place can't be written, since a stale file
    there would silently leak settings into the case.
    """
    targets = []
    for directory in dict.fromkeys([resolve_safe_place(app_dir), app_dir]):
        path = os.path.join(directory, SETTINGS_FILENAME)
        with open(path, "w", newline="", encoding="latin-1") as f:
            f.write(text)
        targets.append(path)
    return targets


def load_baseline() -> str:
    with open(BASELINE_PATH, encoding="latin-1", newline="") as f:
        return f.read()
