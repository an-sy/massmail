#!/bin/bash
# ============================================================
#  Massen-Mail Tool – Mac Installer (Apple Silicon & Intel)
#  Einmal ausführen → MassenMail.app wird gebaut
# ============================================================

clear
echo ""
echo "━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━"
echo "   📧  Massen-Mail Tool – Mac Installer"
echo "━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━"
echo ""

SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)"
cd "$SCRIPT_DIR"

# Chip erkennen
ARCH=$(uname -m)
if [[ "$ARCH" == "arm64" ]]; then
    echo "  🍎 Apple Silicon erkannt (M1/M2/M3)"
    BREW_PREFIX="/opt/homebrew"
else
    echo "  🍎 Intel Mac erkannt"
    BREW_PREFIX="/usr/local"
fi
echo ""

# ── 1. Homebrew ───────────────────────────────────────────────
echo "── [1/4] Homebrew prüfen..."
if ! command -v brew &>/dev/null; then
    echo "  Installiere Homebrew..."
    /bin/bash -c "$(curl -fsSL https://raw.githubusercontent.com/Homebrew/install/HEAD/install.sh)"
    eval "$($BREW_PREFIX/bin/brew shellenv)"
    echo "eval \"\$($BREW_PREFIX/bin/brew shellenv)\"" >> ~/.zprofile
    echo "  ✅ Homebrew installiert"
else
    eval "$($BREW_PREFIX/bin/brew shellenv)"
    echo "  ✅ Homebrew OK"
fi

# ── 2. Python 3.11 + tkinter ─────────────────────────────────
echo ""
echo "── [2/4] Python 3.11 + tkinter installieren..."

brew install python@3.11 python-tk@3.11 2>&1 | grep -E "(Already|Pouring|Error|Warning)" || true
export PATH="$BREW_PREFIX/opt/python@3.11/bin:$PATH"
PYTHON="$BREW_PREFIX/opt/python@3.11/bin/python3.11"

if $PYTHON -c "import tkinter" &>/dev/null; then
    echo "  ✅ Python $($PYTHON --version) + tkinter OK"
else
    echo "  ❌ tkinter fehlt! Bitte manuell: brew install python-tk@3.11"
    exit 1
fi

# ── 3. PyInstaller ────────────────────────────────────────────
echo ""
echo "── [3/4] PyInstaller installieren..."
$PYTHON -m pip install pyinstaller --quiet --break-system-packages 2>/dev/null || \
$PYTHON -m pip install pyinstaller --quiet
echo "  ✅ PyInstaller OK"

# ── 4. App bauen ──────────────────────────────────────────────
echo ""
echo "── [4/4] MassenMail.app bauen..."
rm -rf build dist MassenMail.spec 2>/dev/null

$PYTHON -m PyInstaller \
    --windowed \
    --onefile \
    --name "MassenMail" \
    --hidden-import tkinter \
    --hidden-import tkinter.ttk \
    --hidden-import csv \
    --noconfirm \
    --clean \
    massmail.py 2>&1 | grep -E "(Building|ERROR|completed|successfully)" || true

if [ -f "dist/MassenMail" ]; then
    # Gatekeeper entfernen
    xattr -cr dist/MassenMail 2>/dev/null || true
    xattr -cr dist/MassenMail.app 2>/dev/null || true
    chmod +x dist/MassenMail

    echo ""
    echo "━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━"
    echo "  ✅  FERTIG!"
    echo ""
    echo "  App: dist/MassenMail.app"
    echo "  → Doppelklick zum Starten"
    echo "  → Outlook muss geöffnet sein!"
    echo "━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━"
    echo ""
    read -p "  App jetzt starten? (j/n): " antwort
    if [[ "$antwort" == "j" || "$antwort" == "J" ]]; then
        open -a "Microsoft Outlook" 2>/dev/null || true
        sleep 2
        open dist/MassenMail.app 2>/dev/null || ./dist/MassenMail
    else
        open dist/
    fi
else
    echo ""
    echo "  ❌ Build fehlgeschlagen!"
    echo ""
    echo "  Direkt mit Python starten:"
    echo "  $PYTHON massmail.py"
    echo ""
    read -p "  Direkt starten? (j/n): " antwort
    if [[ "$antwort" == "j" || "$antwort" == "J" ]]; then
        open -a "Microsoft Outlook" 2>/dev/null || true
        sleep 2
        $PYTHON massmail.py
    fi
fi
