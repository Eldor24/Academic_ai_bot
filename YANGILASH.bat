@echo off
chcp 65001 >nul
title Academic Bot - Serverga va GitHub'ga yuklash
cd /d "%~dp0"

echo ============================================
echo   Academic Bot - BIR TUGMADA YANGILASH
echo   1/2: Oracle server   2/2: GitHub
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

echo [1/2] Serverga yuklanmoqda... users.json va .env serverda o'zgarmaydi
echo.
powershell -NoProfile -ExecutionPolicy Bypass -Command "& { $ErrorActionPreference='Stop'; & '.\deploy\upload.ps1' -Key $env:KEY; if ($LASTEXITCODE) { exit $LASTEXITCODE } }"
if errorlevel 1 (
    echo.
    echo [XATO] Serverga yuklab bo'lmadi. GitHub'ga yuklash ham to'xtatildi.
    echo Yuqoridagi xabarni Claude'ga yuboring.
    pause
    exit /b 1
)
echo.
echo ✅ Server yangilandi.
echo.
echo [2/2] GitHub'ga yuklanmoqda...
echo.
call "%~dp0githubga_yuklash.bat"
