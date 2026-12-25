@echo off
title Resource Demand & Fulfillment Tracker
cd /d "%~dp0"
echo Starting Resource Demand ^& Fulfillment Tracker on http://127.0.0.1:8080 ...
start "" http://127.0.0.1:8080
python server.py 8080
pause
