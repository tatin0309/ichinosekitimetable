@echo off
chcp 65001 >nul
echo 一関営業所 時刻表フォーマット解析ツールを起動します (http://localhost:8010/) ...
start "" "http://localhost:8010/"
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0web\local_server.ps1" -Port 8010
