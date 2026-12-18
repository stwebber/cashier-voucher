@echo off
rem Cashier Voucher - build EXE with PyInstaller
rem NOTE: keep this file pure ASCII (see start.bat for the reason).
setlocal
pushd "%~dp0"
title Build Cashier Voucher EXE

rem --- Detect Python 3 (py launcher first, then python, then python3) ---
rem Each candidate must really run and report version 3, so the
rem Microsoft Store stub "python" shortcut is rejected.
set "PY="
py -3 -c "import sys;exit(0 if sys.version_info[0]==3 else 1)" >nul 2>&1
if not errorlevel 1 set "PY=py -3"
if defined PY goto :py_found
python -c "import sys;exit(0 if sys.version_info[0]==3 else 1)" >nul 2>&1
if not errorlevel 1 set "PY=python"
if defined PY goto :py_found
python3 -c "import sys;exit(0 if sys.version_info[0]==3 else 1)" >nul 2>&1
if not errorlevel 1 set "PY=python3"
if defined PY goto :py_found
echo [ERROR] Python 3 was not found on this computer.
echo Please install Python from https://www.python.org/downloads/
echo During installation, tick "Add python.exe to PATH", then run this file again.
pause
popd
exit /b 1
:py_found

echo Installing build packages (PyInstaller, python-docx, customtkinter)...
%PY% -m pip install -r requirements.txt pyinstaller
if not errorlevel 1 goto :build_exe
echo.
echo [ERROR] Package installation failed. Check the network and run again.
pause
popd
exit /b 1

:build_exe
echo.
echo Building cashier-voucher.exe, please wait (about 1-3 minutes)...
echo Tip: building on a local disk (C: or D:) is faster and more reliable
echo than building directly on a network share folder.
%PY% -m PyInstaller cashier-voucher.spec --noconfirm --clean
if not errorlevel 1 goto :build_done
echo.
echo [ERROR] Build failed. Please screenshot the messages above.
pause
popd
exit /b 1

:build_done
echo.
echo [OK] EXE is at dist\cashier-voucher.exe
echo Give that exe to colleagues; they can double-click it without Python.
echo Settings (settings.json) and output files are stored next to the exe.
pause
popd
endlocal
