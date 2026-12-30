#!/usr/bin/env bash
# Triggers a conformance test run on the remote Windows control server and
# streams its progress. Reads SSH_HOST and port from remote.conf.
#
# Usage:
#   ./remote_run.sh                              # run all tests, stream events
#   ./remote_run.sh --filter "rcd_defaults$"     # filter by regex
#   ./remote_run.sh --manifest PATH              # manifest (relative to repo root)
#   ./remote_run.sh --no-cleanup                 # keep VB6 output dirs
#   ./remote_run.sh --verbose                    # verbose logging
#   ./remote_run.sh --deadline SECONDS           # give up watching after N s (default 1500; exit 3)
#   ./remote_run.sh --abort-on-deadline          # also abort the server run when the deadline hits
#   ./remote_run.sh --events [RUN_ID]            # print all events of a run (default: latest)
#   ./remote_run.sh --log [RUN_ID]               # print tail of a run's stdout.log
#   ./remote_run.sh --abort                      # kill the current run
#   ./remote_run.sh --status                     # check server status
#   ./remote_run.sh --results                    # get last run results
#   ./remote_run.sh --reload                     # git pull + restart server
#
# Exit codes (run mode): 0 all cases ok, 1 some case failed, 2 could not start,
# 3 deadline exceeded, 4 server unreachable for >60s.
# Evidence for non-ok cases is mirrored to conformance/automation/runs/<run_id>/<case_id>/.

set -euo pipefail

SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)"
CONF="$SCRIPT_DIR/remote.conf"

if [ ! -f "$CONF" ]; then
    echo "Error: $CONF not found." >&2
    exit 1
fi

SSH_HOST=""
SERVER_PORT="8377"
AUTH_TOKEN=""
while IFS="=" read -r key value; do
    key=$(echo "$key" | tr -d '\r')
    value=$(echo "$value" | tr -d '\r')
    case "$key" in
        SSH_HOST)    SSH_HOST="$value" ;;
        SERVER_PORT) SERVER_PORT="$value" ;;
        AUTH_TOKEN)  AUTH_TOKEN="$value" ;;
    esac
done < "$CONF"

if [ -z "$SSH_HOST" ]; then
    echo "Error: remote.conf must define SSH_HOST." >&2
    exit 1
fi

if [ -z "$AUTH_TOKEN" ]; then
    echo "Error: remote.conf must define AUTH_TOKEN." >&2
    exit 1
fi

BASE_URL="http://${SSH_HOST}:${SERVER_PORT}"

# Parse arguments
FILTER=""
MANIFEST=""
NO_CLEANUP=false
VERBOSE=false
DEADLINE=1500
ABORT_ON_DEADLINE=false
RUN_ARG=""
MODE="run"

while [ $# -gt 0 ]; do
    case "$1" in
        --filter)    FILTER="$2"; shift 2 ;;
        --manifest)  MANIFEST="$2"; shift 2 ;;
        --no-cleanup) NO_CLEANUP=true; shift ;;
        --verbose|-v) VERBOSE=true; shift ;;
        --deadline)  DEADLINE="$2"; shift 2 ;;
        --abort-on-deadline) ABORT_ON_DEADLINE=true; shift ;;
        --status)    MODE="status"; shift ;;
        --results)   MODE="results"; shift ;;
        --reload)    MODE="reload"; shift ;;
        --abort)     MODE="abort"; shift ;;
        --events|--log)
            MODE="${1#--}"; shift
            if [ $# -gt 0 ] && [[ "$1" != --* ]]; then RUN_ARG="$1"; shift; fi
            ;;
        *) echo "Unknown argument: $1" >&2; exit 1 ;;
    esac
done

# Query string for endpoints that take an optional run id.
RUN_QS=""
if [ -n "$RUN_ARG" ]; then RUN_QS="run=$RUN_ARG"; fi

case "$MODE" in
    status)
        curl -s -H "Authorization: Bearer $AUTH_TOKEN" "$BASE_URL/status" | python3 -m json.tool
        ;;
    reload)
        echo "Reloading server (git pull + restart)..."
        RESP=$(curl -s -X POST -H "Authorization: Bearer $AUTH_TOKEN" "$BASE_URL/reload")
        echo "$RESP" | python3 -m json.tool
        echo ""
        echo "Waiting for server to restart..."
        sleep 2
        # Poll until server is back
        for i in $(seq 1 10); do
            if curl -s -H "Authorization: Bearer $AUTH_TOKEN" "$BASE_URL/status" > /dev/null 2>&1; then
                echo "Server is back up."
                exit 0
            fi
            sleep 1
        done
        echo "Warning: server did not come back within 12 seconds."
        exit 1
        ;;
    results)
        curl -s -H "Authorization: Bearer $AUTH_TOKEN" "$BASE_URL/results" | python3 -c "
import sys, json
d = json.load(sys.stdin)
if d.get('log_tail'):
    print(d['log_tail'])
    print()
print('Run:', d.get('run_id'))
print('Exit code:', d.get('exit_code'))
print('Counts:', d.get('counts'))
if d.get('running'):
    print('(still running)')
"
        ;;
    abort)
        curl -s -X POST -H "Authorization: Bearer $AUTH_TOKEN" "$BASE_URL/abort" | python3 -m json.tool
        ;;
    log)
        curl -s -H "Authorization: Bearer $AUTH_TOKEN" "$BASE_URL/log?$RUN_QS"
        ;;
    events)
        curl -s -H "Authorization: Bearer $AUTH_TOKEN" "$BASE_URL/events?since=0&$RUN_QS" \
            | python3 -c "
import sys, json
for e in json.load(sys.stdin).get('events', []):
    print(json.dumps(e))
"
        ;;
    run)
        BODY=$(FILTER="$FILTER" MANIFEST="$MANIFEST" NO_CLEANUP="$NO_CLEANUP" VERBOSE="$VERBOSE" python3 -c '
import json, os
b = {}
if os.environ["FILTER"]: b["filter"] = os.environ["FILTER"]
if os.environ["MANIFEST"]: b["manifest"] = os.environ["MANIFEST"]
if os.environ["NO_CLEANUP"] == "true": b["no_cleanup"] = True
if os.environ["VERBOSE"] == "true": b["verbose"] = True
print(json.dumps(b))
')
        echo "Sending run request to $BASE_URL/run ..."
        echo "  Body: $BODY"

        RESP=$(curl -s --max-time 30 -X POST -H "Authorization: Bearer $AUTH_TOKEN" -H "Content-Type: application/json" -d "$BODY" "$BASE_URL/run" || true)
        RUN_ID=$(echo "$RESP" | python3 -c "
import sys, json
try:
    print(json.load(sys.stdin).get('run_id') or '')
except ValueError:
    print('')
")
        if [ -z "$RUN_ID" ]; then
            echo "Error: run did not start. Response: $RESP" >&2
            exit 2
        fi
        echo "Run started: $RUN_ID"
        echo ""

        # The watcher polls /events, prints concise lines, enforces the deadline
        # and the unreachable-server limit, and mirrors evidence for failed cases.
        BASE_URL="$BASE_URL" AUTH_TOKEN="$AUTH_TOKEN" RUN_ID="$RUN_ID" DEADLINE="$DEADLINE" \
        ABORT_ON_DEADLINE="$ABORT_ON_DEADLINE" LOCAL_RUNS="$SCRIPT_DIR/runs" \
        python3 - <<'PYEOF'
import json, os, sys, time, urllib.error, urllib.parse, urllib.request

BASE = os.environ["BASE_URL"]
TOKEN = os.environ["AUTH_TOKEN"]
RUN_ID = os.environ["RUN_ID"]
DEADLINE = float(os.environ["DEADLINE"])
ABORT = os.environ["ABORT_ON_DEADLINE"] == "true"
LOCAL = os.path.join(os.environ["LOCAL_RUNS"], RUN_ID)
POLL = 2.0
UNREACHABLE_LIMIT = 60.0


def request(path, method="GET", timeout=15):
    req = urllib.request.Request(BASE + path, method=method,
                                 headers={"Authorization": "Bearer " + TOKEN})
    with urllib.request.urlopen(req, timeout=timeout) as r:
        return r.read()


def get_json(path):
    return json.loads(request(path))


def fmt(e):
    t = e.get("type")
    if t == "run_start":
        return "Run start: %s cases (%s)" % (e.get("cases"), e.get("otsoft"))
    if t == "case_start":
        return None  # reported on case_end
    if t == "step":
        d = e.get("detail")
        return "  . %s: %s%s" % (e.get("case"), e.get("step"), " (%s)" % d if d else "")
    if t == "dialog":
        return '  ! dialog "%s": %s [%s]' % (
            e.get("title"), " ".join(str(e.get("text", "")).split()),
            ("clicked %s" % e.get("button")) if e.get("scripted") else
            ("unscripted, clicked %s" % e.get("button")))
    if t == "case_end":
        idx = case_index.get(e.get("case"), "?/?")
        dur = e.get("duration")
        dur_s = " (%.1fs)" % dur if isinstance(dur, (int, float)) else ""
        if e.get("status") == "ok":
            return "[%s] %s ... ok%s" % (idx, e.get("case"), dur_s)
        ev = e.get("evidence")
        return "[%s] %s ... FAIL %s: %s%s%s" % (
            idx, e.get("case"), e.get("status"), e.get("detail", ""), dur_s,
            " (evidence: runs/%s/%s)" % (RUN_ID, ev) if ev else "")
    if t == "run_end":
        extra = " [%s]" % e["aborted"] if e.get("aborted") else ""
        return "Run end%s: counts=%s exit_code=%s" % (extra, e.get("counts"), e.get("exit_code"))
    return json.dumps(e)


def mirror(case_id):
    """Download screenshot/windows.json for a failed case; print local paths."""
    d = os.path.join(LOCAL, case_id)
    os.makedirs(d, exist_ok=True)
    for name in ("screenshot.png", "windows.json"):
        try:
            data = request("/file?run=%s&path=%s" % (
                RUN_ID, urllib.parse.quote(case_id + "/" + name)), timeout=30)
        except (urllib.error.URLError, OSError) as ex:
            print("  (could not fetch %s/%s: %s)" % (case_id, name, ex))
            continue
        p = os.path.join(d, name)
        with open(p, "wb") as f:
            f.write(data)
        print("  saved %s" % p)


case_index = {}
failed = []
run_end = None
since = 0
start = time.time()
last_ok = time.time()

while run_end is None:
    if time.time() - start > DEADLINE:
        print("\nDEADLINE of %ds exceeded; the server run %s" % (
            DEADLINE, "is being aborted." if ABORT else "is still going (not aborted)."))
        try:
            if ABORT:
                request("/abort", method="POST")
            print(request("/log?run=%s&tail=4000" % RUN_ID).decode("utf-8", "replace"))
        except (urllib.error.URLError, OSError) as ex:
            print("(could not fetch log: %s)" % ex)
        sys.exit(3)
    try:
        resp = get_json("/events?run=%s&since=%d" % (RUN_ID, since))
        last_ok = time.time()
    except (urllib.error.URLError, OSError, ValueError) as ex:
        if time.time() - last_ok > UNREACHABLE_LIMIT:
            print("\nERROR: server unreachable for >%ds (%s). The run may still be going; "
                  "check with --status / --events %s" % (UNREACHABLE_LIMIT, ex, RUN_ID))
            sys.exit(4)
        time.sleep(POLL)
        continue
    since = resp["next"]
    for e in resp["events"]:
        if e.get("type") == "case_start":
            case_index[e.get("case")] = "%s/%s" % (e.get("index"), e.get("total"))
        line = fmt(e)
        if line:
            print(line, flush=True)
        if e.get("type") == "case_end" and e.get("status") != "ok":
            failed.append(e.get("case"))
        if e.get("type") == "run_end":
            run_end = e
    if run_end is None:
        if not resp["running"] and not resp["events"]:
            # Process is gone but no run_end was written: do one last read, then give up.
            time.sleep(POLL)
            final = get_json("/events?run=%s&since=%d" % (RUN_ID, since))
            if not final["events"] and not final["running"]:
                print("ERROR: run finished without a run_end event. Log tail:")
                print(request("/log?run=%s&tail=4000" % RUN_ID).decode("utf-8", "replace"))
                sys.exit(1)
            continue
        time.sleep(POLL)

print("\nSummary: %s" % run_end.get("counts"))
for case_id in failed:
    print("Evidence for %s:" % case_id)
    mirror(case_id)
sys.exit(0 if run_end.get("exit_code") == 0 else 1)
PYEOF
        ;;
esac
