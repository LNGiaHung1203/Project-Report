#!/bin/bash
echo "=== Project-Report Setup ==="

# Check Python
if ! command -v python3 &>/dev/null && ! command -v python &>/dev/null; then
    echo "[ERROR] Python is not installed. Install from https://www.python.org/downloads/"
    exit 1
fi

PYTHON=$(command -v python3 || command -v python)
echo "[1/3] Python found: $($PYTHON --version)"

# Install dependencies
echo "[2/3] Installing dependencies..."
$PYTHON -m pip install -r requirements.txt || { echo "[ERROR] pip install failed."; exit 1; }

# Launch app
echo "[3/3] Launching app at http://localhost:8506 ..."
streamlit run app.py
