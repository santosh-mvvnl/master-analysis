@echo off
title UPPCL Master Billing Dynamic Pivot Portal
echo ========================================================
echo Launching UPPCL Dynamic Excel Pivot Analytics Portal
echo Sourcing: D:\Master Data\102026 (All 155 Columns Available)
echo ========================================================
echo Opening browser at http://localhost:8502 ...
start "" http://localhost:8502
python -m streamlit run portal.py --server.port 8502 --server.headless false
pause
