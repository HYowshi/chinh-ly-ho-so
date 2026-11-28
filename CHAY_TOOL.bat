@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo ========================================================
echo   DANG KHOI DONG TOOL CHINH LY HO SO LUU TRU...
echo   Trinh duyet se tu dong mo trong giay lat.
echo ========================================================
python app.py
pause
