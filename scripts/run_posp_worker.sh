#!/bin/bash
set -Eeuo pipefail

PROJECT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"
PYTHON="$PROJECT_DIR/.venv/bin/python"
MANAGE="$PROJECT_DIR/manage.py"

if [[ ! -x "$PYTHON" ]]; then
  echo "POSP virtual-environment Python not found: $PYTHON" >&2
  exit 1
fi
if [[ ! -f "$MANAGE" ]]; then
  echo "Django manage.py not found: $MANAGE" >&2
  exit 1
fi

cd "$PROJECT_DIR"
if [[ -f "$PROJECT_DIR/.env" ]]; then
  set -a
  # shellcheck disable=SC1091
  source "$PROJECT_DIR/.env"
  set +a
fi
export PYTHONPATH="$PROJECT_DIR/posp_project${PYTHONPATH:+:$PYTHONPATH}"

# Docker/PostgreSQL may start after the macOS login session. Wait until the
# configured Django database is accepting connections before starting worker.
echo "[$(date)] POSP worker launcher started; checking database availability."
until "$PYTHON" "$MANAGE" shell -c \
  'from django.db import connections; connections["default"].ensure_connection()' \
  >/dev/null 2>&1; do
  echo "[$(date)] PostgreSQL is not ready; retrying in 5 seconds."
  sleep 5
done

echo "[$(date)] PostgreSQL is available; starting POSP import worker."
exec "$PYTHON" "$MANAGE" run_import_worker --poll-seconds 3
