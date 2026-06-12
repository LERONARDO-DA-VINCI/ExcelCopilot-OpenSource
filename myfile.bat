@echo off
title Excel AI Server
echo ============================================================
echo   Excel AI Task Pane Server
echo   Starting on http://localhost:5005
echo ============================================================
echo.
echo Keep this window open while using Excel AI.
echo Close it when done.
echo.

REM Check if DEEPSEEK_API_KEY is set
if "%DEEPSEEK_API_KEY%"=="" (
    echo WARNING: DEEPSEEK_API_KEY is not set.
    echo Set it now or AI calls will fail.
    echo.
    set /p DEEPSEEK_API_KEY="Paste your DeepSeek API key and press Enter: "
    echo.
)

python server.py
pause