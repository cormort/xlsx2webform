#!/usr/bin/env bash
# Start script for local development
set -euo pipefail
cd "$(dirname "$0")"

if [ -z "${ADMIN_PASSWORD:-}" ]; then
    echo "ERROR: ADMIN_PASSWORD environment variable must be set before starting." >&2
    exit 1
fi

UVICORN_BIN="uvicorn"
if [ -x ".venv/bin/uvicorn" ]; then
    UVICORN_BIN=".venv/bin/uvicorn"
fi

HOST="${HOST:-127.0.0.1}"
PORT="${PORT:-7860}"

exec "$UVICORN_BIN" backend.main:app --host "$HOST" --port "$PORT" --reload --reload-dir backend
