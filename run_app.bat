@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo Dang khoi dong Phan mem Doi chieu Hoa don va Cong no - http://127.0.0.1:8765 ...
if exist "C:\Program Files\Python313\python.exe" (
    "C:\Program Files\Python313\python.exe" app.py
) else (
    python app.py
)
if errorlevel 1 pause
