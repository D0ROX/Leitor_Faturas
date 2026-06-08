@echo off
setlocal
cd /d "%~dp0"

where py >nul 2>nul
if %errorlevel%==0 (
  set "PY=py"
) else (
  set "PY=python"
)

%PY% -m pip install -r requirements.txt
%PY% -m PyInstaller --noconfirm --clean --onefile --name LeitorDeFaturas --add-data "static;static" --add-data "templates;templates" app.py

echo.
echo Executavel gerado em: %CD%\dist\LeitorDeFaturas.exe
pause
