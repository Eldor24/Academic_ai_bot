@echo off
chcp 65001 >nul
title Academic Bot - Serverga yuklash
cd /d "%~dp0"

echo ============================================
echo   Academic Bot - Oracle serverga yuklash
echo   users.json va .env serverda o'zgarmaydi
echo ============================================
echo.

set "KEY=%USERPROFILE%\.ssh\oracle.key"
if not exist "%KEY%" (
    echo [XATO] SSH kalit topilmadi: %KEY%
    echo Kalit faylini shu joyga qo'ying, keyin qayta bosing.
    pause
    exit /b 1
)
if not exist "deploy\upload.ps1" (
    echo [XATO] deploy\upload.ps1 topilmadi. Bu faylni bot papkasida ishga tushiring.
    pause
    exit /b 1
)

powershell -NoProfile -ExecutionPolicy Bypass -Command "& { $ErrorActionPreference='Stop'; & '.\deploy\upload.ps1' -Key $env:KEY; if ($LASTEXITCODE) { exit $LASTEXITCODE } }"
if errorlevel 1 (
    echo.
    echo [XATO] Serverga yuklab bo'lmadi. Yuqoridagi xabarni Claude'ga yuboring.
) else (
    echo.
    echo ✅ Server yangilandi, bot qayta ishga tushirildi.
)
pause
