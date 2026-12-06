@echo off
REM Launch Streamlit app from repository root (Windows)
REM Usage: double-click this file or run from cmd/powershell.
cd /d %~dp0
streamlit run extractors\newindia_extractor.py --server.headless true
