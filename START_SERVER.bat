@echo off
cd /d E:\bill
echo.
echo Installing dependencies...
call npm install
echo.
echo Starting server...
echo.
echo ========================================
echo   Open browser: http://localhost:3000
echo ========================================
echo.
node server.js
pause

