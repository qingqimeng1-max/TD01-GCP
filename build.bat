@echo off
REM 打包单文件 exe。运行后会生成 dist\CRA监查问题打印工具.exe
setlocal
cd /d "%~dp0"
call venv\Scripts\activate.bat

pyinstaller --noconfirm --clean --onefile --windowed ^
  --paths . ^
  --paths vendor ^
  --collect-data timiniprint ^
  --collect-all bleak ^
  --collect-all crc8 ^
  --name "CRA监查问题打印工具" ^
  app.py

echo.
echo 打包完成，产物：dist\CRA监查问题打印工具.exe
endlocal
pause
