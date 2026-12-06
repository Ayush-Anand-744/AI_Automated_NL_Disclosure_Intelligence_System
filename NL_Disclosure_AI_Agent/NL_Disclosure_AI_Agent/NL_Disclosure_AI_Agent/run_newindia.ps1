# Launch Streamlit for New India extractor and open browser
Push-Location $PSScriptRoot
Start-Process -NoNewWindow -FilePath "powershell" -ArgumentList "-NoExit","-Command","streamlit run extractors\newindia_extractor.py --server.headless true --logger.level info"
Start-Sleep -Seconds 3
Start-Process "http://localhost:8501"
Pop-Location
