@echo off
setlocal enabledelayedexpansion
chcp 65001 >nul
title Cong DLA AI - Local AI ^& Management AI
cd /d "E:\Al Local"

echo ========================================================
echo   KHOI DONG CONG DLA AI
echo   Truong Dai hoc Kinh te Cong nghiep Long An (DLA)
echo ========================================================
echo.

REM Tai bien moi truong tu .env
for /f "usebackq tokens=1,* delims==" %%A in (".env") do (
    set "key=%%A"
    set "val=%%B"
    if not "!key!"=="" if not "!key:~0,1!"=="#" (
        set "!key!=!val!"
    )
)

REM Kiem tra dich vu Ollama
curl -s http://127.0.0.1:11434/api/tags >nul 2>&1
if errorlevel 1 (
    echo [INFO] Dang khoi dong dich vu Ollama...
    start "" /B ollama serve
    timeout /t 3 /nobreak >nul
) else (
    echo [OK] Ollama dang hoat dong tai http://127.0.0.1:11434
)

echo.
echo [INFO] Dang khoi dong Cong DLA AI tai:
echo        - May nay : http://localhost:!PORT!
for /f "tokens=2 delims=:" %%I in ('ipconfig ^| findstr /R /C:"IPv4 Address"') do (
    set "ip=%%I"
    set "ip=!ip: =!"
    echo        - Mang LAN: http://!ip!:!PORT!
)
echo.
echo [LUU Y] Giu cua so nay mo khi su dung. Nhan Ctrl+C de dung.
echo.

"E:\Al Local\venv\Scripts\open-webui.exe" serve --host !HOST! --port !PORT!
pause
