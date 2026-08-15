#!/bin/bash
# SharePoint RAG API — Linux / macOS Start Script
# Usage: ./run.sh
# Optional port override: PORT=9000 ./run.sh

set -e

PORT="${PORT:-8000}"

# Guard: venv must exist
if [ ! -f ".venv/bin/python" ]; then
    echo "ERROR: Virtual environment not found. Run ./install.sh first."
    exit 1
fi

# Guard: .env must exist
if [ ! -f ".env" ]; then
    echo "ERROR: .env file not found. Run ./install.sh and fill in your credentials."
    exit 1
fi

source .venv/bin/activate

echo ""
echo "Starting SharePoint RAG API on port $PORT..."
echo "Swagger UI: http://localhost:$PORT/docs"
echo "Press Ctrl+C to stop."
echo ""

PORT=$PORT python api.py
