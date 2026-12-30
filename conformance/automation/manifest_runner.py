"""
Runs manifest cases against VB6 OTSoft, one fresh OTSoft process per case.

VB6 keeps static and module state across runs (FRed `CheckSet`, GLA/NHG
totals, a priori tables...), and settings persist in a file, so each case:

1. deletes VB6's output folder and writes a known settings file,
2. launches OTSoft on the input file under a ProcessMonitor,
3. sets the remaining options through the GUI and runs,
4. collects goldens (or evidence, on failure), and kills OTSoft.

Every case produces one CaseResult and a `case_end` event.
"""

import json
import logging
import os
import re
import shutil
import time
from collections import Counter
from collections.abc import Callable, Sequence
from dataclasses import replace

import file_collector as fc
import settings_file
from supervisor import (
    CaseAborted, CaseResult, CaseStatus, DialogRule, EventLog, Incident, capture_evidence, parse_dialog_rules,
)

logger = logging.getLogger(__name__)

ALGORITHMS = ("rcd", "bcd", "lfcd", "maxent", "factorial_typology", "gla", "nhg")
CLASSICAL = ("rcd", "bcd", "lfcd")
LEARNERS = ("gla", "nhg")
# The committed test sets (keep in step with MANIFESTS in rust/tests/conformance.rs).
DEFAULT_MANIFESTS = (
    os.path.join("conformance", "manifest.real.json"),
    os.path.join("conformance", "manifest.synthetic.json"),
)
CASE_FIELDS = {
    "id", "description", "skip", "normalize", "normalize_reason", "ignore_sections", "input_file",
    "apriori_file", "algorithm", "format", "params", "golden_file", "expected_error", "schedule_file",
    # automation-only
    "dialogs", "side_files", "settings", "timeout",
}

# Dialogs VB6 shows on normal runs, answered for every case and not recorded.
DEFAULT_DIALOG_RULES = [
    # MyMaxEnt.frm PrintAHeader: a leftover debugging MsgBox on every batch MaxEnt run.
    DialogRule(match=r"Trying to print; mhtmfile is", button="OK", record=False),
    # The GLA form checks the candidate history menu by default, and "Multiple runs" reloads the
    # form, so Stochastic OT runs 2 and up show this. The driver unchecks it for single runs.
    DialogRule(match=r"difficult to track the probability of candidates", button="OK", record=False),
]

# Ways VB6 itself can fail (the other statuses mean trouble in the automation).
VB6_FAILURES = (CaseStatus.DIALOG, CaseStatus.RUNTIME_ERROR, CaseStatus.CRASH, CaseStatus.EXITED,
                CaseStatus.HANG)

# The counts on GLA's "Multiple runs" menu.
MULTIPLE_RUNS = (10, 100, 1000)

SORTED_COPY_MENU = ("&Options", "On ranking, save copy of input file, &sorted by rank")


def load_manifests(repo_root: str, manifests: Sequence[str] = DEFAULT_MANIFESTS) -> list[dict]:
    """The cases of all the manifests, in order. Case ids must be unique across them."""
    cases = []
    for manifest in manifests:
        with open(os.path.join(repo_root, manifest), encoding="utf-8") as f:
            cases += json.load(f)["cases"]
    repeated = [case_id for case_id, n in Counter(c["id"] for c in cases).items() if n > 1]
    if repeated:
        raise ValueError(f"case ids used more than once: {repeated}")
    return cases


def validate_case(case: dict):
    """Reject manifest mistakes before launching anything (pure)."""
    unknown = set(case) - CASE_FIELDS
    if unknown:
        raise ValueError(f"{case.get('id')}: unknown fields {sorted(unknown)}")
    if case.get("algorithm") not in ALGORITHMS:
        raise ValueError(f"{case.get('id')}: algorithm must be one of {ALGORITHMS}")
    if case.get("format", "text") not in ("text", "html"):
        raise ValueError(f"{case['id']}: format must be text or html")
    if case.get("schedule_file") and case["algorithm"] not in LEARNERS:
        raise ValueError(f"{case['id']}: schedule_file is only for {LEARNERS}")
    runs = fc.multiple_runs(case)
    if runs is not None and (case["algorithm"] != "gla" or runs not in MULTIPLE_RUNS):
        raise ValueError(f"{case['id']}: multiple_runs is only for gla, one of {MULTIPLE_RUNS}")
    parse_dialog_rules(case)
    expected_failure(case)


def expected_failure(case: dict) -> CaseStatus | None:
    """The status VB6 must end with, for a case with `expected_error` (pure)."""
    error = case.get("expected_error")
    if error is None:
        return None
    if set(error) != {"vb6_status", "rust_code"}:
        raise ValueError(f"{case['id']}: expected_error needs exactly vb6_status and rust_code")
    status = CaseStatus(error["vb6_status"])
    if status not in VB6_FAILURES:
        raise ValueError(f"{case['id']}: {status.value} is not a VB6 failure")
    return status


def check_expected_failure(case: dict, result: CaseResult, repo_root: str) -> CaseResult:
    """
    Judge a finished `expected_error` case: failing as expected is success, and what VB6
    said becomes the golden file. Any other ending (including success) fails the case.
    """
    expected = expected_failure(case)
    if expected is None:
        return result
    if result.status is not expected:
        detail = f"expected {expected.value}, got {result.status.value} {result.detail}".rstrip()
        return replace(result, status=CaseStatus.DRIVER_ERROR, detail=detail)
    written = fc.write_failure_golden(case, repo_root=repo_root, status=result.status.value,
                                      detail=result.detail)
    return replace(result, status=CaseStatus.OK, collected=[written])


def filter_cases(cases: list[dict], pattern: str | None) -> list[dict]:
    if not pattern:
        return cases
    regex = re.compile(pattern)
    return [c for c in cases if regex.search(c["id"])]


def configure_and_run(driver, case: dict, output_ready: Callable[[], bool]):
    """GUI steps for one case, after launch (dispatch on algorithm)."""
    algorithm = case["algorithm"]
    params = case.get("params") or {}
    timeout = case.get("timeout")
    kw = {"output_ready": output_ready} | ({"timeout": timeout} if timeout else {})

    driver.set_apriori(bool(case.get("apriori_file")))
    if "save_sorted" in params:
        driver.set_menu_checked(bool(params["save_sorted"]), *SORTED_COPY_MENU)

    if algorithm in CLASSICAL:
        driver.select_classical_ot()
        driver.set_algorithm_variant(algorithm, params)
        driver.configure_ranking_options(params)
        driver.run_rank(**kw)
    elif algorithm == "factorial_typology":
        driver.select_classical_ot()
        driver.configure_factorial_typology(params)
        driver.run_factorial_typology(**kw)
    elif algorithm == "maxent":
        driver.run_maxent(params, **kw)
    elif algorithm in LEARNERS:
        driver.run_learner(algorithm, params, custom_schedule=bool(case.get("schedule_file")), **kw)
    else:  # validate_case guarantees this is unreachable
        raise AssertionError(f"unhandled algorithm {algorithm}")


def prepare_case(case: dict, *, abs_input: str, repo_root: str, otsoft_dir: str):
    """Filesystem setup: clean outputs, settings file, a priori and learning schedule files."""
    fc.reset_output_dir(abs_input)
    text = settings_file.render_settings(
        settings_file.load_baseline(), settings_file.settings_for_case(case, abs_input)
    )
    written = settings_file.install_settings(text, otsoft_dir)
    logger.info("Settings written to %s", ", ".join(written))
    extra_files = {"apriori_file": fc.apriori_dest, "schedule_file": fc.schedule_dest}
    for field, destination in extra_files.items():
        if case.get(field):
            dest = destination(abs_input)
            os.makedirs(os.path.dirname(dest), exist_ok=True)
            shutil.copyfile(os.path.join(repo_root, case[field]), dest)


def run_case(driver, case: dict, *, repo_root: str, run_dir: str, events: EventLog) -> CaseResult:
    """Run one case end to end. Never raises; failures become a CaseResult."""
    case_id = case["id"]
    abs_input = os.path.abspath(os.path.join(repo_root, case["input_file"]))
    evidence_dir = os.path.join(run_dir, case_id)
    started = time.time()
    result = CaseResult(case_id=case_id, status=CaseStatus.OK)

    def step(name: str, detail: str = ""):
        events.emit("step", case=case_id, step=name, **({"detail": detail} if detail else {}))

    try:
        validate_case(case)
        step("prepare")
        prepare_case(case, abs_input=abs_input, repo_root=repo_root,
                     otsoft_dir=os.path.dirname(driver.otsoft_path))
        since = time.time()
        output_ready = fc.OutputReady(fc.main_output_path(abs_input, case), since,
                                      last_run=fc.multiple_runs(case))

        step("launch")
        driver.start(abs_input, case_id=case_id,
                     rules=parse_dialog_rules(case) + DEFAULT_DIALOG_RULES, events=events)
        step("run", case["algorithm"])
        configure_and_run(driver, case, output_ready)
        result.dialogs = list(driver.monitor.dialogs)
        driver.monitor.check()  # a dialog may have appeared right at the end

        step("collect")
        if expected_failure(case):
            raise CaseAborted(Incident(CaseStatus.OK, "finished normally"))
        result.collected = fc.collect_case(case, abs_input=abs_input, since=since,
                                           repo_root=repo_root, dialogs=result.dialogs)
        fc.save_evidence_outputs(abs_input, since, evidence_dir)
    except CaseAborted as e:
        result.status, result.detail = e.incident.status, e.incident.detail
    except Exception as e:
        logger.exception("driver error in %s", case_id)
        result.status, result.detail = CaseStatus.DRIVER_ERROR, f"{type(e).__name__}: {e}"

    result = check_expected_failure(case, result, repo_root)
    if result.status is not CaseStatus.OK:
        if driver.monitor:
            result.dialogs = list(driver.monitor.dialogs)
        try:
            capture_evidence(evidence_dir, pid=driver.pid, info={
                "case": case, "status": result.status.value, "detail": result.detail,
                "dialogs": result.dialogs,
            })
            fc.save_evidence_outputs(abs_input, started, evidence_dir)
            result.evidence = os.path.relpath(evidence_dir, run_dir)
        except Exception as e:
            logger.warning("evidence capture failed: %s", e)

    driver.close()
    result.duration = round(time.time() - started, 1)
    return result


def run_all(
    driver,
    *,
    repo_root: str,
    run_dir: str,
    events: EventLog,
    manifests: Sequence[str] = DEFAULT_MANIFESTS,
    filter_pattern: str | None = None,
    no_cleanup: bool = False,
) -> list[CaseResult]:
    cases = filter_cases(load_manifests(repo_root, manifests), filter_pattern)
    events.emit("run_start", cases=len(cases), otsoft=driver.otsoft_path, manifests=list(manifests))
    results = []
    for index, case in enumerate(cases, start=1):
        events.emit("case_start", case=case["id"], index=index, total=len(cases))
        logger.info("=" * 60)
        logger.info("[%d/%d] %s", index, len(cases), case["id"])
        result = run_case(driver, case, repo_root=repo_root, run_dir=run_dir, events=events)
        logger.info("[%d/%d] %s: %s %s", index, len(cases), case["id"], result.status.value, result.detail)
        events.emit("case_end", case=result.case_id, status=result.status.value, detail=result.detail,
                    duration=result.duration, evidence=result.evidence, collected=result.collected)
        results.append(result)

    if not no_cleanup:
        for input_file in {c["input_file"] for c in cases}:
            shutil.rmtree(fc.output_dir(os.path.join(repo_root, input_file)), ignore_errors=True)
    return results


def summarize(results: list[CaseResult]) -> dict[str, int]:
    return dict(Counter(r.status.value for r in results))
