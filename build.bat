@echo off
cd /d "%~dp0"
where py >nul 2>nul
if errorlevel 1 (
  echo Python nu este instalat. Instaleaza-l de la https://www.python.org/downloads/ ^(bifeaza "Add python.exe to PATH"^).
  pause
  exit /b 1
)
echo Instalez bibliotecile necesare...
py -m pip install --upgrade pip
py -m pip install -r requirements.txt pyinstaller
if errorlevel 1 ( pause & exit /b 1 )
echo Construiesc aplicatia...
py -m PyInstaller --noconfirm --clean --onefile --windowed --name CertificateCES --collect-all customtkinter --add-data "template.xlsx;." --add-data "scoli.csv;." --add-data "termeni.txt;." app.py
if errorlevel 1 ( pause & exit /b 1 )
echo.
echo GATA. Aplicatia este in folderul dist: dist\CertificateCES.exe
pause
