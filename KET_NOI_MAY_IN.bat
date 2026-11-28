@echo off
chcp 65001 >nul
cd /d "%~dp0"
set NO_BROWSER=1
echo ================================================================
echo   CAU NOI DRIVER MAY IN WINDOWS (CHO WEB CHINH-LY-HO-SO)
echo   - Tu dong ket noi danh sach may in USB / LAN / Wi-Fi cua may
echo   - Ho tro in truc tiep 1 cham tu https://chinh-ly-ho-so.vercel.app
echo   - Giu cua so nay mo khi dang in. Bam Ctrl+C de tat.
echo ================================================================
python app.py
pause
