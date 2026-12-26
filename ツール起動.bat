@echo off
chcp 65001 >nul
echo 一関営業所 かんたん時刻表作成アプリを起動します (http://localhost:8010/) ...
start "IchinosekiTimetable Server" /min powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0web\local_server.ps1" -Port 8010
timeout /t 2 /nobreak >nul
start "" "http://localhost:8010/"
