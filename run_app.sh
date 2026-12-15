#!/usr/bin/env bash
# Starts the Income Consolidator UI on this computer only (127.0.0.1).
# Close this terminal, press Ctrl+C, or use "Quit app" in the sidebar to stop it.
cd "$(dirname "$0")" || exit 1
[ -f venv/bin/activate ] && source venv/bin/activate
streamlit run app.py --server.address 127.0.0.1 --server.port 8501 --browser.gatherUsageStats false
