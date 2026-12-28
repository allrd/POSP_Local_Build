#!/bin/bash
set -Eeuo pipefail

PROJECT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"
LABEL="com.posp.local.worker"
PLIST_DIR="$HOME/Library/LaunchAgents"
PLIST_PATH="$PLIST_DIR/$LABEL.plist"
WORKER_SCRIPT="$PROJECT_DIR/scripts/run_posp_worker.sh"
LOG_DIR="$PROJECT_DIR/logs"

if [[ ! -x "$PROJECT_DIR/.venv/bin/python" ]]; then
  echo "Cannot find $PROJECT_DIR/.venv/bin/python. Activate/create the project virtual environment first." >&2
  exit 1
fi
if [[ ! -f "$PROJECT_DIR/manage.py" ]]; then
  echo "Cannot find $PROJECT_DIR/manage.py. Run this installer from the POSP project scripts folder." >&2
  exit 1
fi
if [[ ! -f "$WORKER_SCRIPT" ]]; then
  echo "Missing worker launcher: $WORKER_SCRIPT" >&2
  exit 1
fi
if pgrep -f '[m]anage.py run_import_worker' >/dev/null 2>&1; then
  echo "A POSP worker is already running. Stop the existing worker before installing this LaunchAgent." >&2
  exit 1
fi

mkdir -p "$PLIST_DIR" "$LOG_DIR"
chmod +x "$WORKER_SCRIPT"

# Generate a plist with safely escaped paths, including paths containing spaces.
python3 - "$PROJECT_DIR" "$WORKER_SCRIPT" "$PLIST_PATH" "$LOG_DIR" <<'PY'
import os
import plistlib
import sys

project_dir, worker_script, plist_path, log_dir = sys.argv[1:]
label = "com.posp.local.worker"
python_path = os.path.join(project_dir, ".venv", "bin", "python")
plist = {
    "Label": label,
    "ProgramArguments": ["/bin/bash", worker_script],
    "WorkingDirectory": project_dir,
    "RunAtLoad": True,
    "KeepAlive": True,
    "ThrottleInterval": 10,
    "ProcessType": "Background",
    "EnvironmentVariables": {
        "PATH": os.pathsep.join([
            os.path.dirname(python_path),
            "/opt/homebrew/bin",
            "/usr/local/bin",
            "/usr/bin",
            "/bin",
            "/usr/sbin",
            "/sbin",
        ]),
        "PYTHONUNBUFFERED": "1",
    },
    "StandardOutPath": os.path.join(log_dir, "posp_worker.log"),
    "StandardErrorPath": os.path.join(log_dir, "posp_worker_error.log"),
}
with open(plist_path, "wb") as handle:
    plistlib.dump(plist, handle, sort_keys=True)
os.chmod(plist_path, 0o644)
PY

# Reload idempotently if this LaunchAgent was installed before.
launchctl bootout "gui/$(id -u)" "$PLIST_PATH" >/dev/null 2>&1 || true
launchctl bootstrap "gui/$(id -u)" "$PLIST_PATH"
launchctl kickstart -k "gui/$(id -u)/$LABEL"

sleep 2
echo "POSP background worker LaunchAgent installed and started."
echo "Service: gui/$(id -u)/$LABEL"
echo "Logs: $LOG_DIR/posp_worker.log"
echo "Errors: $LOG_DIR/posp_worker_error.log"
echo
echo "Check status with: launchctl print gui/$(id -u)/$LABEL"
echo "The worker will start at login and automatically process batches uploaded through the UI."
