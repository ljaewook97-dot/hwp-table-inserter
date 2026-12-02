@echo off
rem ASCII only on purpose: Korean text in .bat files breaks in cmd (code page 949).
cd /d "%~dp0"

set PY=python
where python >nul 2>nul
if errorlevel 1 set PY=py -3

echo [1/3] Installing PyInstaller and pywin32 ...
%PY% -m pip install --upgrade pyinstaller pywin32
if errorlevel 1 goto fail

echo [2/3] Building exe ...
%PY% -m PyInstaller --noconfirm --clean --noconsole --onefile --name HwpTableInserter --hidden-import win32com.client --hidden-import pythoncom hwp_table_inserter.pyw
if errorlevel 1 goto fail

echo [3/3] Copying templates, fixed and fonts folders ...
if not exist dist\templates mkdir dist\templates
if not exist dist\fixed mkdir dist\fixed
if exist templates xcopy /e /i /y templates dist\templates >nul
if exist fixed xcopy /e /i /y fixed dist\fixed >nul

if not exist dist\fonts mkdir dist\fonts
if exist fonts xcopy /e /i /y fonts dist\fonts >nul
if not exist fonts if exist ..\fonts xcopy /e /i /y ..\fonts dist\fonts >nul

echo.
echo DONE: dist\HwpTableInserter.exe
echo Keep the templates, fixed and fonts folders next to the exe.
pause
exit /b 0

:fail
echo.
echo FAILED. Please send the last messages above.
pause
exit /b 1
