@echo off
rem Cashier Voucher - update from GitHub (source version)
rem NOTE: keep this file pure ASCII (see start.bat for the reason).
setlocal
pushd "%~dp0"
git --version >nul 2>&1
if not errorlevel 1 goto :do_pull
echo [ERROR] Git was not found on this computer.
echo Install Git from https://git-scm.com/downloads then run this file again,
echo or download the latest zip and overwrite the program files
echo (settings.json and forms.json are kept, your settings carry over).
pause
popd
exit /b 1
:do_pull
git pull
pause
popd
endlocal
