#!/usr/bin/env bash
# IMP2MET — Imperial→Metric Converter Installer
# Run once: bash install.sh
# Then run: bash start.sh  (opens web app in your browser)
# ==================================================================

set -e

echo ""
echo "  🦞  IMP2MET — Imperial→Metric Converter"
echo "  ========================================"
echo "  One-time setup. Takes ~30 seconds."
echo ""

# ── Find Python ──
PYTHON=""
for cmd in python3 python; do
    if command -v "$cmd" &>/dev/null; then
        ver=$($cmd -c "import sys; print(f'{sys.version_info.major}.{sys.version_info.minor}')")
        major=$($cmd -c "import sys; print(sys.version_info.major)")
        if [ "$major" -ge 3 ]; then
            PYTHON="$cmd"
            echo "  ✅ Python $ver found"
            break
        fi
    fi
done

if [ -z "$PYTHON" ]; then
    echo "  ❌ Python 3.8+ is required."
    echo "  Download from: https://python.org"
    exit 1
fi

# ── Install packages ──
echo ""
echo "  📦 Installing dependencies..."

install_pkg() {
    $PYTHON -m pip install "$@" --quiet --break-system-packages 2>/dev/null || \
    $PYTHON -m pip install "$@" --quiet --user 2>/dev/null || \
    $PYTHON -m pip install "$@" --quiet 2>/dev/null || {
        echo "  ⚠️  Could not auto-install $1."
        echo "     Run: pip install $1"
    }
}

install_pkg flask
install_pkg openpyxl
install_pkg python-docx
install_pkg pandas

# ── PDF support (optional) ──
if command -v pdftotext &>/dev/null; then
    echo "  ✅ PDF support ready (pdftotext found)"
else
    echo "  ⚠️  PDF support needs 'pdftotext':"
    echo "     macOS:  brew install poppler"
    echo "     Ubuntu: sudo apt install poppler-utils"
fi

echo ""
echo "  ========================================"
echo "  ✅ Setup complete!"
echo ""
echo "  To start the app:"
echo ""
echo "    bash start.sh"
echo ""
echo "  Your browser will open. Drop any file"
echo "  to convert imperial → metric instantly."
echo ""
echo "  — Or use the command line —"
echo ""
echo "    python3 imp2met.py filename.xlsx"
echo "    python3 imp2met.py document.docx"
echo ""
echo "  Full guide: QUICKSTART.md"
echo "  ========================================"
