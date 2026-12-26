@echo off
chcp 65001 >nul
title Huan luyen & Dong bo Bieu mau DLA AI
cd /d "E:\Al Local"

echo ========================================================
echo   HUAN LUYEN (DONG BO) BIEU MAU & QUY DINH VAO DLA AI
echo ========================================================
echo.

"E:\Al Local\venv\Scripts\python.exe" "E:\Al Local\scripts\sync_knowledge.py"
echo.
pause
