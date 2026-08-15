# SharePoint RAG API — Windows Installer
# Run this script once on any Windows machine to set up the API.
# Usage: Right-click > Run with PowerShell  OR  .\install.ps1

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

Write-Host ""
Write-Host "======================================"
Write-Host " SharePoint RAG API — Installer"
Write-Host "======================================"
Write-Host ""

# ── 1. Check Python 3.11+ ─────────────────────────────────────────────────────

Write-Host "[1/4] Checking Python version..."

try {
    $ver = & python --version 2>&1
} catch {
    Write-Error "Python not found. Install Python 3.11+ from https://python.org and retry."
    exit 1
}

$match = $ver -match "Python (\d+)\.(\d+)"
if (-not $match) {
    Write-Error "Could not determine Python version. Output was: $ver"
    exit 1
}

$major = [int]$Matches[1]
$minor = [int]$Matches[2]

if ($major -lt 3 -or ($major -eq 3 -and $minor -lt 11)) {
    Write-Error "Python 3.11+ required. Found: $ver"
    exit 1
}

Write-Host "    OK — $ver"


# ── 2. Create virtual environment ─────────────────────────────────────────────

Write-Host ""
Write-Host "[2/4] Setting up virtual environment..."

if (-not (Test-Path ".venv")) {
    python -m venv .venv
    Write-Host "    Created .venv"
} else {
    Write-Host "    .venv already exists — skipping"
}


# ── 3. Install dependencies ───────────────────────────────────────────────────

Write-Host ""
Write-Host "[3/4] Installing dependencies (this may take a few minutes)..."
Write-Host "      sentence-transformers will download PyTorch — expect ~1-2 GB"
Write-Host ""

& .\.venv\Scripts\pip install --upgrade pip --quiet
& .\.venv\Scripts\pip install -r requirements.txt

Write-Host ""
Write-Host "    Dependencies installed."


# ── 4. Set up .env ────────────────────────────────────────────────────────────

Write-Host ""
Write-Host "[4/4] Configuring environment..."

if (-not (Test-Path ".env")) {
    Copy-Item ".env.example" ".env"
    Write-Host ""
    Write-Host "    Created .env from template."
    Write-Host ""
    Write-Host "    ACTION REQUIRED — open .env and fill in these three values:"
    Write-Host "      TENANT_ID      = your Azure AD tenant ID"
    Write-Host "      CLIENT_ID      = your Azure app client ID"
    Write-Host "      CLIENT_SECRET  = your Azure app client secret"
    Write-Host ""
    Write-Host "    Also update DOWNLOAD_PATH to a folder on this machine, e.g.:"
    Write-Host "      DOWNLOAD_PATH=C:/Users/$env:USERNAME/Desktop/sp_output"
} else {
    Write-Host "    .env already exists — skipping."
}


# ── Done ──────────────────────────────────────────────────────────────────────

Write-Host ""
Write-Host "======================================"
Write-Host " Installation complete!"
Write-Host "======================================"
Write-Host ""
Write-Host " Next steps:"
Write-Host "   1. Edit .env with your credentials (if not done already)"
Write-Host "   2. Start the API:  .\run.ps1"
Write-Host "   3. Open docs:      http://localhost:8000/docs"
Write-Host ""
