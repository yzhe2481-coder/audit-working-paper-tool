@echo off
chcp 65001 >nul
cd /d %~dp0
echo [1/3] Checking Python...
where python >nul 2>nul
if %errorlevel%==0 (set PY=python) else (set PY=py)
%PY% --version
echo [2/3] Installing PyInstaller, openpyxl and customtkinter...
%PY% -m pip install --upgrade pyinstaller openpyxl customtkinter
echo [3/3] Building exe (takes a few minutes)...
%PY% -m PyInstaller --onefile --windowed --name "审计底稿工具" --add-data "templates;templates" --collect-all customtkinter audit_tool_gui.py
echo.
echo Done. The exe is in dist\审计底稿工具.exe
echo Copy it together with the templates folder if you move it elsewhere.
pause
