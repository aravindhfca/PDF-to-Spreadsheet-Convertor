#!/bin/bash

# ============================================================
#  PDF to Excel Converter - Mac/Linux Launcher
# ============================================================

GREEN='\033[0;32m'
RED='\033[0;31m'
YELLOW='\033[1;33m'
NC='\033[0m' # No Color

echo ""
echo "  ============================================"
echo "   PDF to Excel Converter - Mac/Linux Launcher"
echo "  ============================================"
echo ""

# ── Check for Python 3 ───────────────────────────────────────
if command -v python3 &>/dev/null; then
    PYTHON=python3
    PIP=pip3
    echo -e "  ${GREEN}[OK]${NC} Python 3 found: $(python3 --version)"
elif command -v python &>/dev/null; then
    # Check it's actually Python 3
    PY_VER=$(python --version 2>&1 | grep -o '[0-9]\+' | head -1)
    if [ "$PY_VER" -ge 3 ]; then
        PYTHON=python
        PIP=pip
        echo -e "  ${GREEN}[OK]${NC} Python found: $(python --version)"
    else
        echo -e "  ${RED}[ERROR]${NC} Python 2 is not supported. Please install Python 3."
        echo ""
        echo "  Mac:   https://www.python.org/downloads/macos/"
        echo "  Or via Homebrew:  brew install python3"
        echo ""
        open "https://www.python.org/downloads/macos/" 2>/dev/null || true
        exit 1
    fi
else
    echo -e "  ${RED}[ERROR]${NC} Python 3 is not installed."
    echo ""
    echo "  Download it from: https://www.python.org/downloads/"
    echo "  Or via Homebrew:  brew install python3"
    echo ""
    # Try to open the URL on Mac
    open "https://www.python.org/downloads/macos/" 2>/dev/null || \
    xdg-open "https://www.python.org/downloads/" 2>/dev/null || true
    exit 1
fi

echo ""

# ── Check for Java ───────────────────────────────────────────
if command -v java &>/dev/null; then
    echo -e "  ${GREEN}[OK]${NC} Java found: $(java -version 2>&1 | head -1)"
else
    echo -e "  ${YELLOW}[WARNING]${NC} Java is not installed. tabula-py requires Java."
    echo ""
    echo "  Mac:   https://www.java.com/en/download/"
    echo "  Or via Homebrew:  brew install --cask temurin"
    echo ""
    echo "  Please install Java and re-run this script."
    open "https://www.java.com/en/download/" 2>/dev/null || \
    xdg-open "https://www.java.com/en/download/" 2>/dev/null || true
    exit 1
fi

echo ""

# ── Upgrade pip ──────────────────────────────────────────────
echo "  Upgrading pip..."
$PYTHON -m pip install --upgrade pip --quiet
echo -e "  ${GREEN}[OK]${NC} pip is up to date."
echo ""

# ── Install packages ─────────────────────────────────────────
echo "  Installing required packages (this may take a minute)..."
echo ""

install_package() {
    PACKAGE=$1
    $PIP install "$PACKAGE" --quiet
    if [ $? -eq 0 ]; then
        echo -e "  ${GREEN}[OK]${NC} $PACKAGE installed."
    else
        echo -e "  ${RED}[ERROR]${NC} Failed to install $PACKAGE."
        exit 1
    fi
}

install_package pandas
install_package tabula-py
install_package openpyxl
install_package xlrd

# ── Mac: ensure tkinter is available ─────────────────────────
# tkinter sometimes needs a separate install on Mac
$PYTHON -c "import tkinter" 2>/dev/null
if [ $? -ne 0 ]; then
    echo ""
    echo -e "  ${YELLOW}[WARNING]${NC} tkinter not found. Attempting fix for Mac..."
    # Try Homebrew python-tk
    if command -v brew &>/dev/null; then
        BREW_PY_VER=$(python3 --version 2>&1 | grep -oE '[0-9]+\.[0-9]+')
        brew install python-tk@$BREW_PY_VER --quiet 2>/dev/null
    else
        echo -e "  ${RED}[ERROR]${NC} Could not install tkinter automatically."
        echo "  Run: brew install python-tk"
        echo "  Or reinstall Python from https://www.python.org/downloads/macos/"
        exit 1
    fi
fi

echo ""
echo "  ============================================"
echo "   All prerequisites installed successfully!"
echo "  ============================================"
echo ""

# ── Launch the app ────────────────────────────────────────────
SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
SCRIPT_PATH="$SCRIPT_DIR/pdf_to_excel_converter.py"

if [ ! -f "$SCRIPT_PATH" ]; then
    echo -e "  ${RED}[ERROR]${NC} Could not find pdf_to_excel_converter.py"
    echo "  Make sure it is in the same folder as this launcher:"
    echo "  $SCRIPT_DIR"
    echo ""
    exit 1
fi

echo "  Launching PDF to Excel Converter..."
echo ""
$PYTHON "$SCRIPT_PATH"

# Keep terminal open if the app crashed
if [ $? -ne 0 ]; then
    echo ""
    echo -e "  ${RED}[ERROR]${NC} The app exited with an error. See message above."
    read -p "  Press Enter to close..."
fi
