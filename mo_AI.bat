@echo off
chcp 65001 >nul
cd /d "%~dp0"
py -m pip install -q pandas openpyxl
where claude >nul 2>nul && (claude & goto end)
where agy >nul 2>nul && (agy & goto end)
echo Máy chưa cài công cụ AI. Mở PowerShell, dán MỘT trong hai dòng sau rồi bấm Enter:
echo   irm https://claude.ai/install.ps1 ^| iex
echo   irm https://antigravity.google/cli/install.ps1 ^| iex
echo Cài xong, đóng cửa sổ này rồi bấm lại mo_AI.bat
:end
pause
