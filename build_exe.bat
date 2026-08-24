@echo off
setlocal
cd /d "%~dp0"
py -3.12 -m PyInstaller --onefile --noconsole --name 环境巡检工具 --runtime-tmpdir . --exclude-module pandas --exclude-module numpy --exclude-module matplotlib --exclude-module PIL --exclude-module scipy "环境巡检工具.py"
if errorlevel 1 exit /b 1
echo.
echo Build complete: dist\环境巡检工具.exe
endlocal
