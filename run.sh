#!/bin/bash
# Starts the tracker on http://127.0.0.1:8501 (put a tunnel in front of it for a public URL).
# Reads TRACKER_PASSWORD (and optionally TRACKER_FILE) from tracker.env in this folder.
set -e
cd "$(dirname "$0")"
if [ -f tracker.env ]; then
  set -a; . ./tracker.env; set +a
fi
if [ -z "$TRACKER_PASSWORD" ]; then
  echo "TRACKER_PASSWORD is not set. Create tracker.env with TRACKER_PASSWORD=your-password" >&2
  exit 1
fi
exec ./.venv/bin/streamlit run app.py
