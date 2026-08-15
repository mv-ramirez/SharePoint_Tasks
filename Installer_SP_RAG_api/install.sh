#!/bin/bash
# SharePoint RAG API — Linux / macOS / SAP BTP Installer
# Run once on any Linux or macOS machine to set up the API.
# Usage: chmod +x install.sh && ./install.sh

set -e

echo ""
echo "======================================"
echo " SharePoint RAG API — Installer"
echo "======================================"
echo ""


# ── 1. Check Python 3.11+ ─────────────────────────────────────────────────────

echo "[1/4] Checking Python version..."

if ! command -v python3 &>/dev/null; then
    echo "ERROR: python3 not found. Install Python 3.11+ and retry."
    exit 1
fi

PYTHON_OK=$(python3 -c "import sys; print('ok' if sys.version_info >= (3, 11) else 'fail')")
PYTHON_VER=$(python3 --version)

if [ "$PYTHON_OK" != "ok" ]; then
    echo "ERROR: Python 3.11+ required. Found: $PYTHON_VER"
    exit 1
fi

echo "    OK — $PYTHON_VER"


# ── 2. Create virtual environment ─────────────────────────────────────────────

echo ""
echo "[2/4] Setting up virtual environment..."

if [ ! -d ".venv" ]; then
    python3 -m venv .venv
    echo "    Created .venv"
else
    echo "    .venv already exists — skipping"
fi


# ── 3. Install dependencies ───────────────────────────────────────────────────

echo ""
echo "[3/4] Installing dependencies (this may take a few minutes)..."
echo "      sentence-transformers will download PyTorch — expect ~1-2 GB"
echo ""

source .venv/bin/activate
pip install --upgrade pip --quiet
pip install -r requirements.txt

echo ""
echo "    Dependencies installed."


# ── 4. Set up .env ────────────────────────────────────────────────────────────

echo ""
echo "[4/4] Configuring environment..."

if [ ! -f ".env" ]; then
    cp .env.example .env
    echo ""
    echo "    Created .env from template."
    echo ""
    echo "    ACTION REQUIRED — open .env and fill in these three values:"
    echo "      TENANT_ID      = your Azure AD tenant ID"
    echo "      CLIENT_ID      = your Azure app client ID"
    echo "      CLIENT_SECRET  = your Azure app client secret"
    echo ""
    echo "    Also update DOWNLOAD_PATH to a writable folder, e.g.:"
    echo "      DOWNLOAD_PATH=/tmp/sp_output"
else
    echo "    .env already exists — skipping."
fi


# ── Done ──────────────────────────────────────────────────────────────────────

echo ""
echo "======================================"
echo " Installation complete!"
echo "======================================"
echo ""
echo " Next steps:"
echo "   1. Edit .env with your credentials (if not done already)"
echo "   2. Start the API:  ./run.sh"
echo "   3. Open docs:      http://localhost:8000/docs"
echo ""
