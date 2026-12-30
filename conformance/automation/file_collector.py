"""
Locates VB6 OTSoft output files and copies them to golden paths.

VB6 writes output to `<input_dir>/FilesFor<name>/`:
- text output: `<name>DraftOutput.txt`
- HTML output: `ResultsFor<name>.htm`
- side files: `<name>FTSum.txt`, `HowIRanked<name>.txt`, `<name>FullHistory.txt`, ...

Per case, the main output goes to the manifest's `golden_file`. Side files
named by the case's `side_files` globs, and the text of recorded dialogs
(`dialogs.txt`), go to `<golden dir>/<case id>/`. Every fresh file in the
output folder is also copied to the run's evidence folder.
"""

import fnmatch
import logging
import os
import shutil
import time

from supervisor import CaseAborted, CaseStatus, DialogRecord, Incident, format_dialog_records

logger = logging.getLogger(__name__)

# NTFS mtimes are precise, but allow for clock granularity on other filesystems.
MTIME_TOLERANCE_SECONDS = 2.0
DIALOGS_FILENAME = "dialogs.txt"


def base_name(input_file: str) -> str:
    """The file name (without extension) VB6 uses in output names."""
    return os.path.splitext(os.path.basename(input_file))[0]


def output_dir(abs_input: str) -> str:
    return os.path.join(os.path.dirname(abs_input), f"FilesFor{base_name(abs_input)}")


def apriori_dest(abs_input: str) -> str:
    """Where VB6 looks for a priori rankings: `FilesFor<name>/<name>apriori.txt`."""
    return os.path.join(output_dir(abs_input), f"{base_name(abs_input)}apriori.txt")


def schedule_dest(abs_input: str) -> str:
    """Where VB6 looks for a custom learning schedule."""
    return os.path.join(output_dir(abs_input), f"{base_name(abs_input)}CustomLearningSchedule.txt")


def multiple_runs(case: dict) -> int | None:
    """How many GLA runs the case makes with the "Multiple runs" menu, if it does."""
    return (case.get("params") or {}).get("multiple_runs")


def main_output_path(abs_input: str, case: dict) -> str:
    """The file that becomes the case's golden_file."""
    if multiple_runs(case):  # the runs' own reports are named 1<name>, 2<name>, ...
        return os.path.join(os.path.dirname(abs_input), "CollateRuns.txt")
    name = base_name(abs_input)
    html = case.get("format", "text") == "html"
    filename = f"ResultsFor{name}.htm" if html else f"{name}DraftOutput.txt"
    return os.path.join(output_dir(abs_input), filename)


def golden_case_dir(case: dict, repo_root: str) -> str:
    """Folder for a case's side-file goldens and recorded dialogs."""
    return os.path.join(repo_root, os.path.dirname(case["golden_file"]), case["id"])


def reset_output_dir(abs_input: str):
    """Delete VB6's output folder so nothing from an earlier case can be collected."""
    shutil.rmtree(output_dir(abs_input), ignore_errors=True)
    if os.path.exists(output_dir(abs_input)):
        raise OSError(f"could not remove {output_dir(abs_input)} (file in use?)")


def is_fresh(path: str, since: float) -> bool:
    return os.path.getmtime(path) >= since - MTIME_TOLERANCE_SECONDS


class OutputReady:
    """
    Callable for driver waits: true once the output exists, is fresh, is
    non-empty, and its size didn't change since the previous call. With
    `last_run`, CollateRuns.txt must also have reached that run's output lines.
    """

    def __init__(self, path: str, since: float, last_run: int | None = None):
        self.path = path
        self.since = since
        self.last_run = last_run
        self._last_size: int | None = None

    def __call__(self) -> bool:
        try:
            size = os.path.getsize(self.path)
            fresh = is_fresh(self.path, self.since)
        except OSError:
            self._last_size = None
            return False
        stable = size > 0 and fresh and size == self._last_size
        self._last_size = size
        return stable and self._has_last_run()

    def _has_last_run(self) -> bool:
        if self.last_run is None:
            return True
        with open(self.path, "rb") as f:
            return f"\nO\t{self.last_run}\t".encode() in f.read()


def fresh_outputs(abs_input: str, since: float) -> list[str]:
    """Files in the output folder written during this case, sorted by name."""
    directory = output_dir(abs_input)
    if not os.path.isdir(directory):
        return []
    paths = [os.path.join(directory, f) for f in sorted(os.listdir(directory))]
    return [p for p in paths if os.path.isfile(p) and is_fresh(p, since)]


def save_evidence_outputs(abs_input: str, since: float, evidence_dir: str) -> list[str]:
    """Copy every fresh output file into the run's evidence folder."""
    dest = os.path.join(evidence_dir, "outputs")
    os.makedirs(dest, exist_ok=True)
    copied = []
    for path in fresh_outputs(abs_input, since):
        shutil.copy2(path, dest)
        copied.append(os.path.basename(path))
    return copied


def collect_case(
    case: dict,
    *,
    abs_input: str,
    since: float,
    repo_root: str,
    dialogs: list[DialogRecord],
) -> list[str]:
    """
    Copy a finished case's goldens into place. Returns repo-relative paths
    written. Raises CaseAborted (MISSING_OUTPUT / STALE_OUTPUT) if the main
    output or a requested side file is absent or older than the case.
    """
    source = main_output_path(abs_input, case)
    if not os.path.exists(source) or os.path.getsize(source) == 0:
        raise CaseAborted(Incident(CaseStatus.MISSING_OUTPUT, f"{os.path.basename(source)} not written"))
    if not is_fresh(source, since):
        age = time.time() - os.path.getmtime(source)
        raise CaseAborted(Incident(CaseStatus.STALE_OUTPUT, f"{os.path.basename(source)} is {age:.0f}s old"))

    written = []

    def put(src: str, rel_dest: str):
        rel_dest = rel_dest.replace(os.sep, "/")
        if rel_dest in written:  # overlapping side_files globs
            return
        dest = os.path.join(repo_root, rel_dest)
        os.makedirs(os.path.dirname(dest), exist_ok=True)
        shutil.copyfile(src, dest)
        written.append(rel_dest)

    put(source, case["golden_file"])

    case_dir = os.path.relpath(golden_case_dir(case, repo_root), repo_root)
    fresh = [os.path.basename(p) for p in fresh_outputs(abs_input, since)]
    for pattern in case.get("side_files") or []:
        matches = fnmatch.filter(fresh, pattern)
        if not matches:
            raise CaseAborted(Incident(CaseStatus.MISSING_OUTPUT, f"no fresh side file matches {pattern!r}"))
        for filename in matches:
            put(os.path.join(output_dir(abs_input), filename), os.path.join(case_dir, filename))

    recorded = format_dialog_records(dialogs)
    if recorded:
        dest = os.path.join(repo_root, case_dir, DIALOGS_FILENAME)
        os.makedirs(os.path.dirname(dest), exist_ok=True)
        with open(dest, "w", encoding="utf-8", newline="\n") as f:
            f.write(recorded)
        written.append(os.path.join(case_dir, DIALOGS_FILENAME).replace(os.sep, "/"))

    for rel in written:
        logger.info("Collected %s", rel)
    return written


def write_failure_golden(case: dict, *, repo_root: str, status: str, detail: str) -> str:
    """Write how VB6 failed as the golden of an `expected_error` case. Returns its path."""
    dest = os.path.join(repo_root, case["golden_file"])
    os.makedirs(os.path.dirname(dest), exist_ok=True)
    with open(dest, "w", encoding="utf-8", newline="\n") as f:
        f.write(f"status: {status}\n{detail}\n")
    logger.info("Collected %s", case["golden_file"])
    return case["golden_file"]
