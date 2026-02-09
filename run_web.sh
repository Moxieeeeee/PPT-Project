#!/bin/bash
# Run the web app (use python3 if python is not available)
cd "$(dirname "$0")"
if command -v python3 &>/dev/null; then
  python3 app.py
elif command -v python &>/dev/null; then
  python app.py
else
  echo "Python not found. Install Python 3 and try again."
  exit 1
fi
