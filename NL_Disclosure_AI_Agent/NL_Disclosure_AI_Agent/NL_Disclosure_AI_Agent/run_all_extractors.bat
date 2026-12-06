@echo off
cd /d %~dp0
start cmd /k "streamlit run extractors\newindia_extractor.py --server.headless true --logger.level info"
start cmd /k "streamlit run extractors\aicofindia_extractor.py --server.headless true --logger.level info"
start "" "http://localhost:8501"
