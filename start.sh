#!/usr/bin/env bash
# ============================================================
#  IMP2MET — One-Click Launcher (Mac / Linux)
# ============================================================
#  Opens the web app in your browser.
#  First run: bash install.sh (one-time setup)
#  Then:      bash start.sh
#
#  If you prefer the command line:
#    python3 imp2met.py yourfile.xlsx
# ============================================================

set -e

SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)"
cd "$SCRIPT_DIR"

# Find a free port
PORT=8090
while ss -tlnp | grep -q ":$PORT " 2>/dev/null || \
      lsof -ti:$PORT >/dev/null 2>&1 || \
      fuser $PORT/tcp >/dev/null 2>&1; do
    PORT=$((PORT + 1))
done

echo ""
echo "  🦞  IMP2MET — Imperial→Metric Converter"
echo "  ========================================"
echo ""
echo "  Starting web interface on port $PORT..."
echo ""

# Launch the app
python3 webapp/app.py &
APP_PID=$!

# Wait for it to be ready
for i in $(seq 1 10); do
    if curl -so /dev/null "http://localhost:$PORT" 2>/dev/null; then
        break
    fi
    sleep 0.5
done

echo ""
echo "  ✅ App is running!"
echo "  📂 Open this in your browser:"
echo ""
echo "     → http://localhost:$PORT"
echo ""
echo "  📋 Quick demos built in: Invoice · Recipe · Shipping"
echo "  🛑 Press Ctrl+C to stop"
echo ""

# Try to open browser automatically
if command -v open &>/dev/null; then
    open "http://localhost:$PORT" 2>/dev/null || true
elif command -v xdg-open &>/dev/null; then
    xdg-open "http://localhost:$PORT" 2>/dev/null || true
fi

# Wait for user to Ctrl+C
wait $APP_PID 2>/dev/null
