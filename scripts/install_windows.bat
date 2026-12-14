@echo off
chcp 65001 >nul
setlocal EnableDelayedExpansion

echo ====================================================================
echo   Antigravity Office ^& HTML Viewer v1.8.0 - Windows Offline Installer
echo   Supports: .docx / .doc / .xlsx / .xlsm / .xls / .pptx / .ppt / .html / .md
echo ====================================================================
echo.

set "ROOT=%~dp0"
if "%ROOT:~-1%"=="\" set "ROOT=%ROOT:~0,-1%"

if exist "%ROOT%\..\office-viewer\plugin.json" (
    set "SRC=%ROOT%\..\office-viewer"
) else if exist "%ROOT%\office-viewer\plugin.json" (
    set "SRC=%ROOT%\office-viewer"
) else if exist "%ROOT%\plugin.json" (
    set "SRC=%ROOT%"
) else (
    echo [Error] plugin.json not found in "%ROOT%\..\office-viewer" or "%ROOT%".
    echo Please extract the full archive and run this script.
    echo.
    pause
    exit /b 1
)

set "DEST=%USERPROFILE%\.gemini\config\plugins\office-viewer"
for %%I in ("%SRC%") do set "SRC_CANON=%%~fI"
for %%I in ("%DEST%") do set "DEST_CANON=%%~fI"
if "%SRC_CANON:~-1%"=="\" set "SRC_CANON=%SRC_CANON:~0,-1%"
if "%DEST_CANON:~-1%"=="\" set "DEST_CANON=%DEST_CANON:~0,-1%"

if /i "%SRC_CANON%"=="%DEST_CANON%" (
    echo [1/3] Plugin is already located at "%DEST%".
    goto :validate
)

echo [1/3] Installing plugin files to: "%DEST%"
if not exist "%USERPROFILE%\.gemini\config\plugins" (
    mkdir "%USERPROFILE%\.gemini\config\plugins"
)

if exist "%DEST%" (
    rmdir /s /q "%DEST%" 2>nul
)
if not exist "%DEST%" mkdir "%DEST%"

copy /y "%SRC%\plugin.json" "%DEST%\plugin.json" >nul
copy /y "%SRC%\mcp_config.json" "%DEST%\mcp_config.json" >nul
if exist "%SRC%\README.md" copy /y "%SRC%\README.md" "%DEST%\README.md" >nul
if exist "%SRC%\LICENSE" copy /y "%SRC%\LICENSE" "%DEST%\LICENSE" >nul
xcopy "%SRC%\assets" "%DEST%\assets" /E /I /H /Y /Q >nul
xcopy "%SRC%\server" "%DEST%\server" /E /I /H /Y /Q >nul
xcopy "%SRC%\ui" "%DEST%\ui" /E /I /H /Y /Q >nul

if not exist "%DEST%\server\server.mjs" (
    echo [Error] Installation incomplete: missing server\server.mjs.
    pause
    exit /b 1
)

:validate
echo [2/3] Validating installed plugin...
where agy >nul 2>nul
if %errorlevel%==0 (
    agy plugin validate "%DEST%" --strict
) else (
    echo       agy CLI not found in PATH; skipped CLI validation.
)

echo.
echo [3/3] Installation complete (Office Viewer v1.8.0)!
echo.
pause
endlocal
