#!/bin/bash
clear
echo "======================================"
echo "   CloudBus - Bus Pass System"
echo "======================================"
echo ""

# Check Python
if ! command -v python3 &> /dev/null; then
    echo "ERROR: Python3 is not installed."
    echo "Install it from https://www.python.org or via your package manager."
    exit 1
fi

cd "$(dirname "$0")/backend"

echo "Installing dependencies..."
pip3 install flask openpyxl pandas PyJWT xlsxwriter --quiet --break-system-packages 2>/dev/null \
  || pip3 install flask openpyxl pandas PyJWT xlsxwriter --quiet

echo ""
echo "  Open browser at: http://localhost:5000"
echo "  Admin Login    : admin@buspass.com / admin@123"
echo ""
echo "  Press Ctrl+C to stop the server"
echo "======================================"
echo ""
python3 app.py
