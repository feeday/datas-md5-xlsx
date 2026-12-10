@echo off
setlocal
cd /d "%~dp0"
py -3.12 -m pip install -r requirements.txt || goto fail
py -3.12 -m PyInstaller --noconfirm --clean --onefile --windowed --name Datas-MD5-XLSX app.py || goto fail
echo EXE: %CD%\dist\Datas-MD5-XLSX.exe
pause
exit /b 0
:fail
echo Build failed. Install Python 3.12 x64 and check the output above.
pause
exit /b 1
