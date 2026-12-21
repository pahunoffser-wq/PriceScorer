#!/bin/bash
cd "$(dirname "$0")"
if ! lsof -i :8000 >/dev/null 2>&1; then
  nohup ./venv/bin/python -m uvicorn app:app --host 127.0.0.1 --port 8000 > server.log 2>&1 &
  sleep 1.5
fi
open "http://127.0.0.1:8000"
