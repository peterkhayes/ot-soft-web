"""Unit tests for the pure parts of the VB6 automation scripts (run on any OS)."""

import json
import os
import sys
import tempfile
import time
import unittest

AUTOMATION_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, AUTOMATION_DIR)
REPO_ROOT = os.path.dirname(os.path.dirname(AUTOMATION_DIR))

import file_collector as fc  # noqa: E402
import manifest_runner  # noqa: E402
import settings_file as sf  # noqa: E402
import supervisor as sv  # noqa: E402


class RenderSettingsTest(unittest.TestCase):
    BASE = "Key A\r\nold\r\n Key B \r\nold b\r\n"

    def test_replaces_matching_key_case_and_space_insensitively(self):
        out = sf.render_settings(self.BASE, {"key b": "new"})
        self.assertEqual(out, "Key A\r\nold\r\n Key B \r\nnew\r\n")

    def test_appends_missing_key_with_crlf(self):
        out = sf.render_settings(self.BASE.replace("\r\n", "\n"), {"Key C": "c"})
        self.assertEqual(out, self.BASE + "Key C\r\nc\r\n")

    def test_idempotent_without_overrides(self):
        baseline = sf.render_settings(sf.load_baseline(), {})
        self.assertEqual(sf.render_settings(baseline, {}), baseline)

    def test_realistic_case_keeps_every_baseline_key_once(self):
        case = {"algorithm": "gla", "params": {"include_fred": False, "trials": 5}}
        path = os.path.join("C:", "repo", "examples", "Tiny.txt")
        overrides = sf.settings_for_case(case, path)
        baseline = sf.load_baseline()
        out = sf.render_settings(baseline, overrides)
        base_lines = baseline.replace("\r\n", "\n").split("\n")[0:-1:2]
        out_lines = out.split("\r\n")[:-1]
        self.assertEqual(out_lines[0 : 2 * len(base_lines) : 2], base_lines)
        keys = [k.strip().lower() for k in out_lines[::2]]
        self.assertEqual(len(keys), len(set(keys)))
        self.assertIn(sf.KEY_FRED, out_lines)
        self.assertEqual(out_lines[out_lines.index(sf.KEY_FRED) + 1], "no")


class SettingsForCaseTest(unittest.TestCase):
    def test_overrides(self):
        path = os.path.join(os.sep, "repo", "examples", "Tiny.TXT")
        case = {
            "algorithm": "nhg",
            "params": {"use_mib": True, "show_details": False, "trials": 100, "initial_plasticity": 0.5},
            "settings": {sf.KEY_WORD_PROCESSOR: "custom"},
        }
        o = sf.settings_for_case(case, path)
        self.assertEqual(o[sf.KEY_MIB], "yes")
        self.assertEqual(o[sf.KEY_DETAILS], "no")
        self.assertEqual(o["Times to go through forms"], "100")
        self.assertEqual(o["Initial plasticity"], "0.5")
        self.assertEqual(o[sf.KEY_ALGORITHM], "Noisy harmonic grammar")
        self.assertEqual(o[sf.KEY_FILE_NAME], "Tiny")
        self.assertEqual(o[sf.KEY_FILE_SUFFIX], ".txt")
        self.assertEqual(o[sf.KEY_FILE_PATH], os.path.dirname(path) + "\\")
        self.assertEqual(o[sf.KEY_WORD_PROCESSOR], "custom")  # raw settings win

    def test_axis_mode_and_tableaux_depend_on_params(self):
        params = {"axis_mode": "where_needed", "include_tableaux": True}
        ft = sf.settings_for_case({"algorithm": "factorial_typology", "params": params}, "x.txt")
        self.assertEqual((ft[sf.KEY_AXES], ft[sf.KEY_FT_TABLEAUX]), ("where needed", "yes"))
        nhg = sf.settings_for_case({"algorithm": "nhg", "params": params}, "x.txt")
        self.assertNotIn(sf.KEY_FT_TABLEAUX, nhg)
        self.assertEqual(nhg[sf.BOOL_PARAM_KEYS["include_tableaux"]], "yes")

    def test_small_numbers_are_written_without_exponent(self):
        nhg = sf.settings_for_case({"algorithm": "nhg", "params": {"final_plasticity": 1e-07}}, "x.txt")
        self.assertEqual(nhg[sf.NUMBER_PARAM_KEYS["final_plasticity"]], "0.0000001")

    def test_unknown_algorithm_raises(self):
        with self.assertRaises(ValueError):
            sf.settings_for_case({"algorithm": "nope"}, "x.txt")


class ResolveSafePlaceTest(unittest.TestCase):
    def test_resolution(self):
        c = sf.SAFE_PLACE_CANDIDATES

        def fake(table):
            def listdir(d):
                r = table[d]
                if isinstance(r, Exception):
                    raise r
                return r
            return listdir

        self.assertEqual(sf.resolve_safe_place("app", listdir=fake({c[0]: [], c[1]: [], c[2]: ["x"]})), c[2])
        missing = FileNotFoundError()
        self.assertEqual(sf.resolve_safe_place("app", listdir=fake({c[0]: missing, c[1]: ["x"]})), c[1])
        self.assertEqual(sf.resolve_safe_place("app", listdir=fake({c[0]: PermissionError()})), "app")
        self.assertEqual(sf.resolve_safe_place("app", listdir=lambda d: []), "app")


class SupervisorTest(unittest.TestCase):
    def test_dialog_rule_validation(self):
        rule = sv.DialogRule.from_manifest({"match": "hi", "button": "OK"})
        self.assertTrue(rule.record)
        for bad in ({"match": "x"}, {"button": "OK"}, {"match": "x", "button": "OK", "extra": 1},
                    {"match": "(", "button": "OK"}):
            with self.assertRaises((ValueError, Exception), msg=bad):
                sv.DialogRule.from_manifest(bad)

    def test_find_rule_first_match_case_insensitive(self):
        a = sv.DialogRule("title one", "OK")
        b = sv.DialogRule("body", "Yes")
        c = sv.DialogRule("BODY", "No")
        self.assertIs(sv.find_rule([a, b, c], "Title One", "x"), a)
        self.assertIs(sv.find_rule([c, b], "t", "some Body"), c)
        self.assertIsNone(sv.find_rule([a], "t", "x"))

    def test_classification(self):
        self.assertEqual(sv.normalize_caption("&Yes "), "yes")
        self.assertEqual(sv.classify_dialog("Microsoft Visual Basic", "Run-time error '9'"), sv.CaseStatus.RUNTIME_ERROR)
        self.assertEqual(sv.classify_dialog("Caution", "hello"), sv.CaseStatus.DIALOG)
        self.assertEqual(sv.classify_exit(0), sv.CaseStatus.EXITED)
        self.assertEqual(sv.classify_exit(1), sv.CaseStatus.EXITED)
        self.assertEqual(sv.classify_exit(0xC0000005), sv.CaseStatus.CRASH)
        self.assertEqual(sv.timeout_status(2.0), sv.CaseStatus.HANG)
        self.assertEqual(sv.timeout_status(0), sv.CaseStatus.TIMEOUT)

    def test_format_dialog_records(self):
        recs = [
            sv.DialogRecord("T1", "text1", "OK", scripted=True, record=True),
            sv.DialogRecord("hidden", "x", "OK", scripted=True, record=False),
            sv.DialogRecord("T2", "text2", None, scripted=False, record=True),
        ]
        out = sv.format_dialog_records(recs)
        self.assertIn("# T1\ntext1\n> OK\n", out)
        self.assertIn("> (not answered)", out)
        self.assertNotIn("hidden", out)

    def test_event_log(self):
        with tempfile.TemporaryDirectory() as d:
            path = os.path.join(d, "events.jsonl")
            log = sv.EventLog(path)
            log.emit("start", case="a")
            log.emit("end")
            log.close()
            with open(path, encoding="utf-8") as f:
                events = [json.loads(line) for line in f]
        self.assertEqual([e["type"] for e in events], ["start", "end"])
        self.assertTrue(all("t" in e for e in events))
        self.assertEqual(events[0]["case"], "a")
        noop = sv.EventLog(None)
        noop.emit("x")
        noop.close()


class FileCollectorTest(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = tmp.name
        self.input = os.path.join(self.root, "examples", "Tiny.txt")
        self.out_dir = os.path.join(self.root, "examples", "FilesForTiny")
        os.makedirs(self.out_dir)
        self.case = {"id": "c1", "golden_file": "conformance/golden/Tiny/c1.txt"}
        self.since = time.time()

    def write(self, name, text="data", mtime=None):
        path = os.path.join(self.out_dir, name)
        with open(path, "w") as f:
            f.write(text)
        if mtime is not None:
            os.utime(path, (mtime, mtime))
        return path

    def collect(self, dialogs=(), **case_extra):
        return fc.collect_case(
            {**self.case, **case_extra}, abs_input=self.input, since=self.since,
            repo_root=self.root, dialogs=list(dialogs),
        )

    def abort_status(self, **kw):
        with self.assertRaises(sv.CaseAborted) as cm:
            self.collect(**kw)
        return cm.exception.incident.status

    def test_output_ready(self):
        path = os.path.join(self.out_dir, "o.txt")
        ready = fc.OutputReady(path, self.since)
        self.assertFalse(ready())  # missing
        self.write("o.txt", "")
        self.assertFalse(ready())  # empty
        self.write("o.txt", "abc")
        self.assertFalse(ready())  # first sighting of this size
        self.assertTrue(ready())  # unchanged
        self.write("o.txt", "abcdef")
        self.assertFalse(ready())  # grew

    def test_output_ready_waits_for_the_last_run(self):
        path = self.write("CollateRuns.txt", "G\t1\tMax\t 90 \nO\t1\t 1 \n")
        ready = fc.OutputReady(path, self.since, last_run=10)
        self.assertFalse(ready() or ready())
        self.write("CollateRuns.txt", "G\t10\tMax\t 90 \nO\t10\t 1 \n")
        self.assertFalse(ready())
        self.assertTrue(ready())

    def test_output_ready_stale_never_ready(self):
        path = self.write("o.txt", "abc", mtime=self.since - 1000)
        ready = fc.OutputReady(path, self.since)
        self.assertFalse(ready())
        self.assertFalse(ready())

    def test_collect_main_output_and_dialogs(self):
        self.write("TinyDraftOutput.txt", "golden")
        self.assertEqual(self.collect(), [self.case["golden_file"]])  # no dialogs.txt
        with open(os.path.join(self.root, self.case["golden_file"])) as f:
            self.assertEqual(f.read(), "golden")
        rec = [sv.DialogRecord("T", "body", "OK", scripted=True, record=True)]
        written = self.collect(dialogs=rec)
        dialogs_rel = os.path.join("conformance", "golden", "Tiny", "c1", fc.DIALOGS_FILENAME)
        self.assertIn(dialogs_rel, written)
        self.assertTrue(os.path.exists(os.path.join(self.root, dialogs_rel)))

    def test_missing_and_stale(self):
        self.assertEqual(self.abort_status(), sv.CaseStatus.MISSING_OUTPUT)
        self.write("TinyDraftOutput.txt", "old", mtime=self.since - 1000)
        self.assertEqual(self.abort_status(), sv.CaseStatus.STALE_OUTPUT)

    def test_side_files(self):
        self.write("TinyDraftOutput.txt")
        self.write("TinyFTSum.txt", "ft")
        written = self.collect(side_files=["*FTSum.txt"])
        side = os.path.join("conformance", "golden", "Tiny", "c1", "TinyFTSum.txt")
        self.assertIn(side, written)
        self.assertTrue(os.path.exists(os.path.join(self.root, side)))
        self.assertEqual(self.abort_status(side_files=["*Nope.txt"]), sv.CaseStatus.MISSING_OUTPUT)


class ManifestRunnerTest(unittest.TestCase):
    OK = {"id": "x", "algorithm": "rcd"}

    def test_validate_case_rejects_mistakes(self):
        manifest_runner.validate_case(self.OK)
        for bad in (
            {**self.OK, "bogus": 1},
            {**self.OK, "algorithm": "nope"},
            {**self.OK, "format": "pdf"},
            {**self.OK, "dialogs": [{"match": "x"}]},
            {**self.OK, "dialogs": [{"match": "(", "button": "OK"}]},
        ):
            with self.assertRaises(Exception, msg=bad):
                manifest_runner.validate_case(bad)

    def test_expected_error(self):
        case = {**self.OK, "golden_file": "golden/x.txt",
                "expected_error": {"vb6_status": "runtime_error", "rust_code": "boom"}}
        manifest_runner.validate_case(case)
        for error in ({"vb6_status": "ok", "rust_code": "a"}, {"vb6_status": "timeout", "rust_code": "a"},
                      {"vb6_status": "crash"}):
            with self.assertRaises(ValueError, msg=error):
                manifest_runner.validate_case({**case, "expected_error": error})

        with tempfile.TemporaryDirectory() as root:
            def judge(status, detail=""):
                return manifest_runner.check_expected_failure(
                    case, sv.CaseResult(case_id="x", status=status, detail=detail), root)

            result = judge(sv.CaseStatus.RUNTIME_ERROR, "error 9")
            self.assertEqual((result.status, result.collected), (sv.CaseStatus.OK, ["golden/x.txt"]))
            with open(os.path.join(root, "golden", "x.txt")) as f:
                self.assertEqual(f.read(), "status: runtime_error\nerror 9\n")
            self.assertEqual(judge(sv.CaseStatus.OK).status, sv.CaseStatus.DRIVER_ERROR)
            self.assertEqual(judge(sv.CaseStatus.HANG).status, sv.CaseStatus.DRIVER_ERROR)

    def test_load_manifests_rejects_repeated_ids(self):
        with tempfile.TemporaryDirectory() as root:
            with open(os.path.join(root, "m.json"), "w") as f:
                json.dump({"cases": [self.OK]}, f)
            self.assertEqual(manifest_runner.load_manifests(root, ["m.json"]), [self.OK])
            with self.assertRaises(ValueError):
                manifest_runner.load_manifests(root, ["m.json", "m.json"])

    def test_committed_manifests_validate(self):
        cases = manifest_runner.load_manifests(REPO_ROOT)
        self.assertTrue(cases)
        for case in cases:
            with self.subTest(case=case["id"]):
                manifest_runner.validate_case(case)


if __name__ == "__main__":
    unittest.main()
