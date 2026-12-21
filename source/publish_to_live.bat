@echo off
rem Copy the built app to a target deployment folder without touching live waiting-list data.
rem Usage: publish_to_live.bat "C:\Path\To\LiveFolder"
setlocal
set "TEST=%~dp0.."
set "LIVE=%~1"

if "%LIVE%"=="" goto usage
if not exist "%LIVE%\data\waiting_list.csv" goto nolive

tasklist /FI "IMAGENAME eq HomeQueue.exe" | find /I "HomeQueue.exe" >nul
if not errorlevel 1 goto running

echo Publishing to:
echo "%LIVE%"
copy /Y "%TEST%\HomeQueue.exe" "%LIVE%\HomeQueue.exe" >nul || goto failed
copy /Y "%TEST%\README.md" "%LIVE%\README.md" >nul || goto failed
fc /b "%TEST%\HomeQueue.exe" "%LIVE%\HomeQueue.exe" >nul || goto failed
rem Write version file last so open copies detect the update.
copy /Y "%TEST%\app_version.txt" "%LIVE%\app_version.txt" >nul || goto failed
echo.
echo Done. Open copies will display an update notice within a minute.
pause
exit /b 0

:usage
echo Usage: publish_to_live.bat "C:\Path\To\LiveFolder"
pause
exit /b 1

:nolive
echo Target folder does not contain data\waiting_list.csv:
echo "%LIVE%"
pause
exit /b 1

:running
echo HomeQueue is open on this PC. Close it first, then run this again.
pause
exit /b 1

:failed
echo.
echo Copy failed - make sure no one is running HomeQueue from the target folder and try again.
pause
exit /b 1
