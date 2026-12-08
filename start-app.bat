@echo off
title Asset Manager - EMASI Nam Long
echo ========================================================
echo   KHOI DONG HE THONG QUAN LY TAI SAN IT - EMASI NAM LONG
echo ========================================================

echo 1. Dang khoi dong Backend (SQLite Database - Port 4000)...
start "Asset Manager Backend (SQLite)" cmd /k "cd /d %~dp0 && node backend/server.js"
timeout /t 2 /nobreak >nul

echo 2. Dang khoi dong Frontend UI (Port 5174)...
start "Asset Manager Frontend" cmd /k "cd /d %~dp0 && node node_modules\vite\bin\vite.js --host"
timeout /t 2 /nobreak >nul

echo 3. Dang khoi dong Cloudflare Tunnel (492e83fd-4df5-4e76-b752-c459b21a8740)...
start "Cloudflare Tunnel" cmd /k "cloudflared.exe tunnel run --token eyJhIjoiYWQyYzlhMWUyNzE2NmJkNzlhMTdiYWNlZGZmYzk5YzYiLCJ0IjoiNDkyZTgzZmQtNGRmNS00ZTc2LWI3NTItYzQ1OWIyMWE4NzQwIiwicyI6IlpHWmlObUUwT0dRdE5UQTRZaTAwTnpabExUa3pOR1F0TmpsbU1EVmhNakZpTXprdyJ9"
timeout /t 2 /nobreak >nul

start http://localhost:5174
echo ========================================================
echo   DA KHOI DONG THANH CONG!
echo   - Local Web: http://localhost:5174
echo   - Backend SQLite: http://localhost:4000
echo   - Cloudflare Tunnel: Connected (Active)
echo ========================================================
pause
