#!/bin/bash
set -Eeuo pipefail
LABEL="com.posp.local.worker"
PLIST_PATH="$HOME/Library/LaunchAgents/$LABEL.plist"
launchctl bootout "gui/$(id -u)" "$PLIST_PATH" >/dev/null 2>&1 || true
rm -f "$PLIST_PATH"
echo "POSP background worker LaunchAgent stopped and removed."
echo "Project files, database, uploaded files and worker logs were not deleted."
