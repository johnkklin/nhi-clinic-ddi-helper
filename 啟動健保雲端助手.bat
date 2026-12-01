@echo off
chcp 65001 >nul
cd /d "%~dp0"

where pyw >nul 2>nul
if %errorlevel%==0 (
    start "" pyw -3.13-32 nhi_ddi_clinic_5x.py --minimized
    exit /b 0
)

if exist "%LocalAppData%\Programs\Python\Python313-32\pythonw.exe" (
    start "" "%LocalAppData%\Programs\Python\Python313-32\pythonw.exe" nhi_ddi_clinic_5x.py --minimized
    exit /b 0
)

start "" py -3.13-32 nhi_ddi_clinic_5x.py --minimized