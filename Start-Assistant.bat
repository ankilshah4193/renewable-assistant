@echo off
SET OLLAMA_MODELS=%~dp0models
SET OLLAMA_HOST=127.0.0.1:11434
:: ALLOWS GITHUB PAGES TO TALK TO LOCALHOST
SET OLLAMA_ORIGINS=https://ankilshah4193.github.io,https://*.github.io,office.com,microsoft.com

echo [1/2] Starting Local AI Engine (No Internet Required)...
start /min "" "%~dp0ollama.exe" serve

echo [2/2] Checking for Llama 3.1 Brain...
:wait
curl -s http://127.0.0.1:11434/api/tags >nul
if %errorlevel% neq 0 (
    timeout /t 2 >nul
    goto wait
)

echo.
echo =====================================================
echo SUCCESS: AI Assistant is running locally.
echo You can now use the Word Add-in.
echo =====================================================
pause