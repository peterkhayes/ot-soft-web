#!/usr/bin/env python3
"""
CLI entry point for collecting VB6 OTSoft golden files.

Usage:
    python run_tests.py --otsoft-path "C:\\path\\to\\OTSoft.exe"
    python run_tests.py --otsoft-path ... --filter "TinyIllustrativeFile_rcd.*"
    python run_tests.py --otsoft-path ... --manifest conformance/extra.json --run-dir runs/x

Writes `<run-dir>/events.jsonl` (progress, one JSON object per line) and,
for each failed case, `<run-dir>/<case id>/` with a screenshot, window
dump, Windows crash events and the case's outputs.

Exit codes: 0 all cases ok; 1 some case failed; 2 setup error.
"""

import argparse
import logging
import os
import shutil
import subprocess
import sys
from datetime import datetime

AUTOMATION_DIR = os.path.dirname(os.path.abspath(__file__))
AUX_LOCATIONS_FILENAME = "OTSoftAuxiliarySoftwareLocations.txt"
AUX_LOCATIONS_BASELINE = os.path.join(AUTOMATION_DIR, "baseline_aux_locations.txt")

EXIT_OK, EXIT_FAILURES, EXIT_SETUP = 0, 1, 2


def find_repo_root() -> str:
    try:
        return subprocess.run(
            ["git", "rev-parse", "--show-toplevel"], capture_output=True, text=True, check=True,
            cwd=AUTOMATION_DIR,
        ).stdout.strip()
    except (subprocess.CalledProcessError, FileNotFoundError):
        return os.path.dirname(os.path.dirname(AUTOMATION_DIR))


def ensure_aux_locations(otsoft_dir: str):
    """VB6 shows a MsgBox at startup if this file is missing next to the exe."""
    path = os.path.join(otsoft_dir, AUX_LOCATIONS_FILENAME)
    if not os.path.exists(path):
        shutil.copyfile(AUX_LOCATIONS_BASELINE, path)
        logging.info("Installed %s", path)


def parse_args():
    parser = argparse.ArgumentParser(description="Collect VB6 OTSoft golden files via pywinauto.")
    parser.add_argument("--otsoft-path", required=True, help="Path to OTSoft.exe")
    parser.add_argument("--manifest", action="append", default=None,
                        help="Manifest path relative to the repo root; repeatable (default: real + synthetic)")
    parser.add_argument("--filter", default=None, help="Regex on case IDs")
    parser.add_argument("--repo-root", default=None, help="Repository root (auto-detected)")
    parser.add_argument("--run-dir", default=None,
                        help="Where to write events.jsonl and evidence (default: automation/runs/<time>)")
    parser.add_argument("--no-cleanup", action="store_true", help="Keep VB6 output folders")
    parser.add_argument("--verbose", "-v", action="store_true", help="Debug logging")
    return parser.parse_args()


def print_summary(results):
    from manifest_runner import summarize

    print("\n" + "=" * 60)
    print("RESULTS")
    print("=" * 60)
    for status, n in sorted(summarize(results).items()):
        print(f"  {status:15} {n}")
    failed = [r for r in results if r.status.value != "ok"]
    if failed:
        print("\nFailed cases:")
        for r in failed:
            where = f" [evidence: {r.evidence}]" if r.evidence else ""
            print(f"  - {r.case_id}: {r.status.value} — {r.detail}{where}")


def main() -> int:
    args = parse_args()
    logging.basicConfig(
        level=logging.DEBUG if args.verbose else logging.INFO,
        format="%(asctime)s [%(levelname)s] %(name)s: %(message)s",
        datefmt="%H:%M:%S",
        stream=sys.stdout,
    )
    repo_root = args.repo_root or find_repo_root()
    run_dir = os.path.abspath(args.run_dir or os.path.join(
        AUTOMATION_DIR, "runs", datetime.now().strftime("%Y%m%d-%H%M%S")))
    os.makedirs(run_dir, exist_ok=True)

    from supervisor import EventLog

    events = EventLog(os.path.join(run_dir, "events.jsonl"))
    exit_code = EXIT_SETUP
    try:
        if not os.path.isfile(args.otsoft_path):
            raise FileNotFoundError(f"OTSoft.exe not found: {args.otsoft_path}")

        # Imported late so --help and setup errors work without pywinauto.
        import win32_watch
        from manifest_runner import DEFAULT_MANIFESTS, run_all, summarize
        from otsoft_driver import OTSoftDriver

        win32_watch.suppress_crash_ui()
        ensure_aux_locations(os.path.dirname(os.path.abspath(args.otsoft_path)))
        driver = OTSoftDriver(os.path.abspath(args.otsoft_path))
        results = run_all(
            driver, repo_root=repo_root, run_dir=run_dir, events=events,
            manifests=args.manifest or DEFAULT_MANIFESTS, filter_pattern=args.filter,
            no_cleanup=args.no_cleanup,
        )
        print_summary(results)
        exit_code = EXIT_OK if all(r.status.value == "ok" for r in results) else EXIT_FAILURES
        events.emit("run_end", counts=summarize(results), exit_code=exit_code)
    except KeyboardInterrupt:
        events.emit("run_end", counts={}, exit_code=exit_code, aborted="interrupted")
    except Exception as e:
        logging.exception("setup error")
        events.emit("run_end", counts={}, exit_code=exit_code, aborted=f"{type(e).__name__}: {e}")
    finally:
        events.close()
    print(f"\nRun directory: {run_dir}")
    return exit_code


if __name__ == "__main__":
    sys.exit(main())
