# SharePoint RAG API — Windows Start Script
# Usage: .\run.ps1
# Optional port override: .\run.ps1 -Port 9000

param(
    [int]$Port = 8000
)

$ErrorActionPreference = "Stop"

# Guard: venv must exist
if (-not (Test-Path ".venv\Scripts\python.exe")) {
    Write-Error "Virtual environment not found. Run .\install.ps1 first."
    exit 1
}

# Guard: .env must exist
if (-not (Test-Path ".env")) {
    Write-Error ".env file not found. Run .\install.ps1 and fill in your credentials."
    exit 1
}

$env:PORT = $Port

Write-Host ""
Write-Host "Starting SharePoint RAG API on port $Port..."
Write-Host "Swagger UI: http://localhost:$Port/docs"
Write-Host "Press Ctrl+C to stop."
Write-Host ""

& .\.venv\Scripts\python api.py
