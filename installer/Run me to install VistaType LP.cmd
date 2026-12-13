@echo off
rem  VistaType LP - installs VistaType LP on a computer that will not run the Setup .exe.
rem  Close Word and Outlook, then double-click this file.
rem  The work is done by Install-VistaTypeLP.ps1 in the "VistaType LP files" folder.
setlocal
title VistaType LP
set "PS1=%~dp0VistaType LP files\Install-VistaTypeLP.ps1"
set "PSEXE=%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe"
if not exist "%PS1%" goto missing
if not exist "%PSEXE%" goto blocked

rem  The script checks that it is allowed to run, starts the install with no window of its own,
rem  and answers 42. Anything else means Windows did not let it run.
"%PSEXE%" -NoProfile -ExecutionPolicy Bypass -File "%PS1%" -Launch >nul 2>&1
if "%ERRORLEVEL%"=="42" exit /b 0
if "%ERRORLEVEL%"=="43" goto tooold

:blocked
echo.
echo   VistaType LP was not installed.
echo.
echo   Windows did not allow the install script to run. Nothing was changed.
echo.
echo   You can do one of these:
echo     - Right-click the zip you downloaded and choose Properties. If there
echo       is an Unblock box, tick it and click OK. Then extract the zip
echo       again and run this file from the new folder.
echo     - Ask your IT department to allow it.
echo     - Use the "Manual Install" zip from the VistaType LP download page
echo       and follow the steps in its READ ME FIRST file.
echo.
pause
exit /b 1

:tooold
echo.
echo   VistaType LP was not installed. Nothing was changed.
echo.
echo   The PowerShell on this computer is too old for this installer. Use
echo   the "Manual Install" zip from the VistaType LP download page and
echo   follow the steps in its READ ME FIRST file.
echo.
pause
exit /b 1

:missing
echo.
echo   VistaType LP was not installed.
echo.
echo   The "VistaType LP files" folder was not found beside this file.
echo.
echo   If you opened this from inside the zip, close it. Right-click the
echo   zip, choose Extract All, and run this file from the folder that makes.
echo.
pause
exit /b 1
