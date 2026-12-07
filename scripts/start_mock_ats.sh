#!/bin/bash
# Serves the mock job board + ATS at http://localhost:8010 (stop with Ctrl+C).
cd "$(dirname "$0")/../mock-ats" || exit 1
echo "Job board: http://localhost:8010/index.html"
echo "ATS:       http://localhost:8010/ats.html"
python3 -m http.server 8010
