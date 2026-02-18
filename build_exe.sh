#!/bin/bash
# ============================================================================
# build_exe.sh — Build FormatGBG Windows executable (cross-compile or native)
# ============================================================================
#
# Can be used on Linux/macOS to build a native executable, or on Windows
# via Git Bash / WSL.
#
# For cross-compiling to Windows from Linux, consider using Wine + PyInstaller
# or build natively on Windows with build_exe.bat instead.
#
# ============================================================================

set -e

echo ""
echo "============================================"
echo "  FormatGBG - Building Executable"
echo "============================================"
echo ""

# Check Python
if ! command -v python3 &> /dev/null; then
    echo "ERROR: Python 3 is not installed."
    echo "Install it with: sudo apt install python3 python3-pip"
    exit 1
fi

echo "[1/3] Installing dependencies..."
pip3 install python-pptx python-docx Pillow pyinstaller

echo ""
echo "[2/3] Building executable..."

if [ -f "goteborg_logo.png" ]; then
    pyinstaller --onefile --windowed --name "FormatGBG" \
        --add-data "goteborg_logo.png:." \
        format_gbg.py
else
    pyinstaller --onefile --windowed --name "FormatGBG" format_gbg.py
fi

echo ""
echo "[3/3] Build complete!"
echo ""
echo "============================================"
echo "  Executable created: dist/FormatGBG"
echo "============================================"
echo ""
echo "Optional: Place goteborg_logo.png next to the executable"
echo "          for the Göteborgs Stad logo to appear in documents."
echo ""
