@echo off
chcp 65001 >nul
echo ============================================================
echo  一関営業所 時刻表マスターデータ更新（料金表PDF抜け停補完）
echo ============================================================
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0build_master.ps1"
pause
