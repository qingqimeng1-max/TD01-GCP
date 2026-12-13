@echo off
setlocal
cd /d "%~dp0"
set "PYTHON_EXE=%~dp0.python\python.exe"
if not exist "%PYTHON_EXE%" set "PYTHON_EXE=%~dp0venv\Scripts\python.exe"
if not exist "%PYTHON_EXE%" set "PYTHON_EXE=python"
set "PYTHONPATH=%~dp0vendor"
"%PYTHON_EXE%" -m PyInstaller --noconfirm --onefile --windowed ^
  --paths vendor --collect-data timiniprint --collect-all bleak ^
  --collect-all crc8 --name CRA-Label-Print-Tool-V2.0 app.py
exit /b %errorlevel%
