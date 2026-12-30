"""
HTTP control server for running conformance tests on Windows.

Start once on the Windows machine (in an interactive desktop session),
then send requests from Mac to trigger test runs.

Usage (on Windows):
    python conformance\\automation\\server.py --otsoft-path "C:\\path\\to\\OTSoft.exe"

All requests require a Bearer token in the Authorization header.
The token is read from server.conf (AUTH_TOKEN=...) or can be passed via --auth-token.
If no token is configured, the server will generate one on first startup and
write it to server.conf.

Endpoints:
    GET  /status                      server status (running, run_id)
    POST /run                         start a run (JSON body: optional "filter", "manifest",
                                      "no_cleanup", "verbose"); returns {"status","run_id"}
    GET  /events?run=ID&since=N       events.jsonl lines N.. as parsed JSON (run defaults to latest)
    GET  /file?run=ID&path=REL        raw bytes of a file inside the run dir
    GET  /log?run=ID&tail=BYTES       tail of the run's stdout.log
    GET  /results                     running, run_id, exit_code, counts, log_tail
    POST /abort                       kill the current run's process tree
    POST /reload                      git pull and restart the server process

Each run gets conformance/automation/runs/<YYYYMMDD-HHMMSS>/ (passed to run_tests.py
as --run-dir). Runs are killed after --max-run-seconds (default 3600).
"""

import argparse
import hmac
import json
import logging
import os
import re
import secrets
import subprocess
import sys
import threading
from datetime import datetime
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import parse_qs, urlparse

logger = logging.getLogger(__name__)

EVENTS_FILE = "events.jsonl"
STDOUT_LOG = "stdout.log"
RUN_ID_RE = re.compile(r"^[0-9A-Za-z_-]+$")
CONTENT_TYPES = {
    ".png": "image/png",
    ".json": "application/json",
    ".jsonl": "text/plain; charset=utf-8",
    ".txt": "text/plain; charset=utf-8",
    ".log": "text/plain; charset=utf-8",
    ".htm": "text/html; charset=utf-8",
    ".html": "text/html; charset=utf-8",
}
DEFAULT_LOG_TAIL = 20000

# Server state (guarded by _lock)
_state = {
    "running": False,
    "run_id": None,
    "proc": None,
    "exit_code": None,
    "abort_reasons": [],
}
_lock = threading.Lock()


def runs_root() -> str:
    return os.path.join(Handler.repo_root, "conformance", "automation", "runs")


def run_dir_for(run_id):
    """Absolute dir for a run id, or None if the id is malformed."""
    if not run_id or not RUN_ID_RE.match(run_id):
        return None
    return os.path.join(runs_root(), run_id)


def latest_run_id():
    """Current/last run id, falling back to the newest dir on disk."""
    with _lock:
        if _state["run_id"]:
            return _state["run_id"]
    root = runs_root()
    if not os.path.isdir(root):
        return None
    ids = sorted(d for d in os.listdir(root) if os.path.isdir(os.path.join(root, d)))
    return ids[-1] if ids else None


def read_events(run_dir, since):
    """Return (events, next_index) for complete lines of events.jsonl from `since`.

    An incomplete trailing line (no newline yet) is not consumed. Complete lines
    that fail to parse are skipped but still counted.
    """
    path = os.path.join(run_dir, EVENTS_FILE)
    if not os.path.isfile(path):
        return [], since
    with open(path, "rb") as f:
        data = f.read()
    complete = data.split(b"\n")[:-1]  # drop the trailing (possibly partial) piece
    events = []
    for line in complete[since:]:
        try:
            events.append(json.loads(line.decode("utf-8")))
        except ValueError:
            continue
    return events, max(since, len(complete))


def events_have_run_end(run_dir) -> bool:
    events, _ = read_events(run_dir, 0)
    return any(e.get("type") == "run_end" for e in events)


def append_aborted_event(run_dir, reason, exit_code):
    """Append a synthetic run_end event (unless a real one exists)."""
    if events_have_run_end(run_dir):
        return
    path = os.path.join(run_dir, EVENTS_FILE)
    event = {
        "t": datetime.now().isoformat(timespec="seconds"),
        "type": "run_end",
        "aborted": reason,
        "counts": {},
        "exit_code": exit_code,
    }
    prefix = b""
    if os.path.isfile(path) and os.path.getsize(path) > 0:
        with open(path, "rb") as r:
            r.seek(-1, os.SEEK_END)
            if r.read(1) != b"\n":
                prefix = b"\n"  # terminate a partially written line
    with open(path, "ab") as f:
        f.write(prefix + (json.dumps(event) + "\n").encode("utf-8"))


def kill_process_tree(proc):
    """Kill proc and its children (taskkill /T on Windows)."""
    if os.name == "nt":
        try:
            subprocess.run(
                ["taskkill", "/T", "/F", "/PID", str(proc.pid)],
                capture_output=True,
            )
        except OSError as e:
            logger.error("taskkill failed: %s", e)
    try:
        proc.kill()
    except OSError:
        pass


def tail_text(path, nbytes) -> str:
    if not os.path.isfile(path):
        return ""
    with open(path, "rb") as f:
        f.seek(0, os.SEEK_END)
        size = f.tell()
        f.seek(max(0, size - nbytes))
        return f.read().decode("utf-8", errors="replace")


def run_tests(cmd, run_id, run_dir, max_run_seconds, abort_reasons):
    """Run run_tests.py to completion (or timeout/abort); runs in a background thread."""
    exit_code = -1
    try:
        logger.info("Running: %s", " ".join(cmd))
        with open(os.path.join(run_dir, STDOUT_LOG), "wb") as log:
            proc = subprocess.Popen(
                cmd, stdout=log, stderr=subprocess.STDOUT, cwd=Handler.repo_root
            )
            with _lock:
                _state["proc"] = proc
            try:
                exit_code = proc.wait(timeout=max_run_seconds)
            except subprocess.TimeoutExpired:
                logger.error("Run exceeded %ds; killing", max_run_seconds)
                abort_reasons.append("server timeout")
                kill_process_tree(proc)
                exit_code = proc.wait()
        logger.info("Run completed (exit code %d)", exit_code)

        if abort_reasons:
            append_aborted_event(run_dir, abort_reasons[0], exit_code)
        elif exit_code == 0:
            # Auto-commit and push golden files after successful runs
            push_output = commit_and_push_golden()
            with open(os.path.join(run_dir, STDOUT_LOG), "a") as log:
                log.write("\n" + push_output + "\n")
    except Exception as e:
        logger.error("Run failed: %s", e)
        try:
            with open(os.path.join(run_dir, STDOUT_LOG), "a") as log:
                log.write(f"\nserver error: {e}\n")
            append_aborted_event(run_dir, f"server error: {e}", -1)
        except OSError:
            pass
    finally:
        with _lock:
            _state["exit_code"] = exit_code
            _state["proc"] = None
            _state["running"] = False


def commit_and_push_golden() -> str:
    """Commit any new/changed golden files and push to remote."""
    cwd = Handler.repo_root
    lines = []

    subprocess.run(
        ["git", "add", "conformance/golden/"],
        cwd=cwd, capture_output=True, text=True,
    )

    result = subprocess.run(
        ["git", "diff", "--cached", "--quiet"],
        cwd=cwd, capture_output=True, text=True,
    )
    if result.returncode == 0:
        lines.append("No new golden files to commit.")
        return "\n".join(lines)

    result = subprocess.run(
        ["git", "commit", "-m", "Collect golden files from VB6 OTSoft"],
        cwd=cwd, capture_output=True, text=True,
    )
    lines.append(f"git commit: {result.stdout.strip()}")
    logger.info("git commit: %s", result.stdout.strip())

    result = subprocess.run(
        ["git", "push"],
        cwd=cwd, capture_output=True, text=True,
    )
    if result.returncode == 0:
        lines.append("git push: success")
        logger.info("Pushed golden files to remote.")
    else:
        lines.append(f"git push failed: {result.stderr.strip()}")
        logger.error("git push failed: %s", result.stderr.strip())

    return "\n".join(lines)


class Handler(BaseHTTPRequestHandler):
    otsoft_path = ""
    repo_root = ""
    auth_token = ""
    max_run_seconds = 3600

    def _check_auth(self) -> bool:
        """Verify the Authorization header contains the correct Bearer token."""
        auth = self.headers.get("Authorization", "")
        expected = f"Bearer {Handler.auth_token}"
        if hmac.compare_digest(auth, expected):
            return True
        self._json_response({"error": "unauthorized"}, status=401)
        return False

    def _resolve_run(self, query):
        """Return (run_id, run_dir) from ?run= (default latest), or send an error."""
        run_id = (query.get("run") or [None])[0] or latest_run_id()
        run_dir = run_dir_for(run_id)
        if run_dir is None or not os.path.isdir(run_dir):
            self._json_response({"error": "no such run"}, status=404)
            return None, None
        return run_id, run_dir

    def do_GET(self):
        if not self._check_auth():
            return
        url = urlparse(self.path)
        query = parse_qs(url.query)
        try:
            if url.path == "/status":
                with _lock:
                    self._json_response({
                        "status": "ok",
                        "running": _state["running"],
                        "run_id": _state["run_id"],
                    })
            elif url.path == "/results":
                self._handle_results(query)
            elif url.path == "/events":
                self._handle_events(query)
            elif url.path == "/file":
                self._handle_file(query)
            elif url.path == "/log":
                self._handle_log(query)
            else:
                self._json_response({"error": "not found"}, status=404)
        except (ValueError, OSError) as e:
            self._json_response({"error": str(e)}, status=400)

    def _handle_results(self, query):
        run_id, run_dir = self._resolve_run(query)
        with _lock:
            running = _state["running"] and run_id == _state["run_id"]
            exit_code = _state["exit_code"] if run_id == _state["run_id"] else None
        if run_dir is None:
            return
        counts = None
        events, _ = read_events(run_dir, 0)
        for e in events:
            if e.get("type") == "run_end":
                counts = e.get("counts")
                if exit_code is None:
                    exit_code = e.get("exit_code")
        self._json_response({
            "running": running,
            "run_id": run_id,
            "exit_code": exit_code,
            "counts": counts,
            "log_tail": tail_text(os.path.join(run_dir, STDOUT_LOG), DEFAULT_LOG_TAIL),
        })

    def _handle_events(self, query):
        run_id, run_dir = self._resolve_run(query)
        if run_dir is None:
            return
        since = max(0, int((query.get("since") or ["0"])[0]))
        events, next_index = read_events(run_dir, since)
        with _lock:
            running = _state["running"] and run_id == _state["run_id"]
        self._json_response({
            "run_id": run_id,
            "running": running,
            "events": events,
            "next": next_index,
        })

    def _handle_file(self, query):
        run_id, run_dir = self._resolve_run(query)
        if run_dir is None:
            return
        rel = (query.get("path") or [""])[0]
        if not rel:
            self._json_response({"error": "missing path"}, status=400)
            return
        real_root = os.path.realpath(run_dir)
        real_path = os.path.realpath(os.path.join(real_root, rel))
        try:
            inside = os.path.commonpath([real_root, real_path]) == real_root
        except ValueError:  # e.g. different drives on Windows
            inside = False
        if not inside or real_path == real_root:
            self._json_response({"error": "path outside run dir"}, status=400)
            return
        if not os.path.isfile(real_path):
            self._json_response({"error": "file not found"}, status=404)
            return
        ext = os.path.splitext(real_path)[1].lower()
        with open(real_path, "rb") as f:
            data = f.read()
        self._send_bytes(data, CONTENT_TYPES.get(ext, "application/octet-stream"))

    def _handle_log(self, query):
        run_id, run_dir = self._resolve_run(query)
        if run_dir is None:
            return
        nbytes = int((query.get("tail") or [str(DEFAULT_LOG_TAIL)])[0])
        text = tail_text(os.path.join(run_dir, STDOUT_LOG), max(0, nbytes))
        self._send_bytes(text.encode("utf-8"), "text/plain; charset=utf-8")

    def do_POST(self):
        if not self._check_auth():
            return
        path = urlparse(self.path).path
        if path == "/reload":
            self._handle_reload()
        elif path == "/abort":
            self._handle_abort()
        elif path == "/run":
            self._handle_run()
        else:
            self._json_response({"error": "not found"}, status=404)

    def _handle_abort(self):
        with _lock:
            proc = _state["proc"]
            run_id = _state["run_id"]
            reasons = _state["abort_reasons"]
        if proc is None:
            self._json_response({"status": "nothing running", "run_id": run_id})
            return
        reasons.append("aborted by request")
        kill_process_tree(proc)
        self._json_response({"status": "aborting", "run_id": run_id})

    def _handle_run(self):
        # Parse the body before claiming the run slot.
        content_length = int(self.headers.get("Content-Length", 0))
        try:
            body = json.loads(self.rfile.read(content_length)) if content_length > 0 else {}
        except ValueError:
            self._json_response({"error": "invalid JSON body"}, status=400)
            return

        with _lock:
            if _state["running"]:
                self._json_response({"error": "a run is already in progress"}, status=409)
                return
            run_id = datetime.now().strftime("%Y%m%d-%H%M%S")
            abort_reasons = []
            _state.update(
                running=True, run_id=run_id, proc=None, exit_code=None,
                abort_reasons=abort_reasons,
            )

        run_dir = run_dir_for(run_id)
        os.makedirs(run_dir, exist_ok=True)

        cmd = [
            sys.executable,
            os.path.join(Handler.repo_root, "conformance", "automation", "run_tests.py"),
            "--otsoft-path", Handler.otsoft_path,
            "--repo-root", Handler.repo_root,
            "--run-dir", run_dir,
        ]
        if body.get("filter"):
            cmd.extend(["--filter", body["filter"]])
        if body.get("manifest"):
            cmd.extend(["--manifest", body["manifest"]])
        if body.get("no_cleanup"):
            cmd.append("--no-cleanup")
        if body.get("verbose"):
            cmd.append("-v")

        self._json_response({"status": "started", "run_id": run_id})

        threading.Thread(
            target=run_tests,
            args=(cmd, run_id, run_dir, Handler.max_run_seconds, abort_reasons),
            daemon=True,
        ).start()

    def _handle_reload(self):
        """Git pull and restart the server process."""
        with _lock:
            if _state["running"]:
                self._json_response(
                    {"error": "cannot reload while a run is in progress"}, status=409
                )
                return

        # Git pull first
        logger.info("Pulling latest changes...")
        result = subprocess.run(
            ["git", "pull"],
            cwd=Handler.repo_root,
            capture_output=True,
            text=True,
        )
        pull_output = result.stdout.strip()
        logger.info("git pull: %s", pull_output)

        if result.returncode != 0:
            self._json_response({
                "error": "git pull failed",
                "output": result.stderr,
            }, status=500)
            return

        self._json_response({"status": "restarting", "pull": pull_output})

        # Spawn a new server process, then exit this one.
        # Use the absolute path to this script to avoid escaping issues on Windows.
        def restart():
            import time
            time.sleep(0.5)
            script = os.path.abspath(__file__)
            cmd = [sys.executable, script] + sys.argv[1:]
            logger.info("Restarting: %s", cmd)
            subprocess.Popen(cmd, cwd=Handler.repo_root)
            os._exit(0)

        threading.Thread(target=restart, daemon=True).start()

    def _send_bytes(self, body, content_type, status=200):
        self.send_response(status)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def _json_response(self, data, status=200):
        self._send_bytes(json.dumps(data, indent=2).encode(), "application/json", status)

    def log_message(self, format, *args):
        logger.info(format, *args)


def find_repo_root():
    """Walk up from this script to find the repo root."""
    path = os.path.dirname(os.path.abspath(__file__))
    while path != os.path.dirname(path):
        if os.path.isdir(os.path.join(path, ".git")):
            return path
        path = os.path.dirname(path)
    return os.getcwd()


def read_server_conf(script_dir: str) -> dict[str, str]:
    """Read key=value pairs from server.conf."""
    conf_path = os.path.join(script_dir, "server.conf")
    conf = {}
    if os.path.isfile(conf_path):
        with open(conf_path, "r") as f:
            for line in f:
                line = line.strip()
                if not line or line.startswith("#"):
                    continue
                if "=" in line:
                    key, value = line.split("=", 1)
                    conf[key.strip()] = value.strip()
    return conf


def ensure_auth_token(script_dir: str, conf: dict[str, str]) -> str:
    """Return the auth token, generating and saving one if needed."""
    token = conf.get("AUTH_TOKEN", "")
    if token:
        return token

    token = secrets.token_urlsafe(32)
    conf_path = os.path.join(script_dir, "server.conf")
    with open(conf_path, "a") as f:
        f.write(f"\nAUTH_TOKEN={token}\n")
    logger.info("Generated new auth token and saved to server.conf")
    return token


def main():
    parser = argparse.ArgumentParser(description="Conformance test control server.")
    parser.add_argument("--otsoft-path", required=True, help="Path to OTSoft.exe")
    parser.add_argument("--port", type=int, default=8377, help="Port to listen on (default: 8377)")
    parser.add_argument("--repo-root", default=None, help="Repo root (auto-detected if omitted)")
    parser.add_argument("--auth-token", default=None, help="Auth token (read from server.conf if omitted)")
    parser.add_argument("--max-run-seconds", type=int, default=3600,
                        help="Kill a run that exceeds this many seconds (default: 3600)")
    args = parser.parse_args()

    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s [%(levelname)s] %(message)s",
        datefmt="%H:%M:%S",
    )

    script_dir = os.path.dirname(os.path.abspath(__file__))
    conf = read_server_conf(script_dir)

    Handler.otsoft_path = args.otsoft_path
    Handler.max_run_seconds = args.max_run_seconds
    Handler.repo_root = args.repo_root or find_repo_root()
    Handler.auth_token = args.auth_token or ensure_auth_token(script_dir, conf)

    if not os.path.isfile(args.otsoft_path):
        logger.error("OTSoft.exe not found: %s", args.otsoft_path)
        sys.exit(1)

    server = ThreadingHTTPServer(("0.0.0.0", args.port), Handler)
    logger.info("Control server listening on port %d", args.port)
    logger.info("OTSoft path: %s", Handler.otsoft_path)
    logger.info("Repo root: %s", Handler.repo_root)
    logger.info("Auth token: %s...%s", Handler.auth_token[:4], Handler.auth_token[-4:])
    logger.info("Ready for requests from Mac.")

    try:
        server.serve_forever()
    except KeyboardInterrupt:
        logger.info("Shutting down.")
        server.shutdown()


if __name__ == "__main__":
    main()
