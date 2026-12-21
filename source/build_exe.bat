@echo off
cd /d "%~dp0"
echo Building HomeQueue.exe ...
rem Version stamp: baked into the exe, and written next to it so open copies can spot an update.
python -c "import datetime; open(r'%~dp0ui\build_version.txt', 'w').write(datetime.datetime.now().strftime('%%Y-%%m-%%d %%H:%%M:%%S'))" || goto failed
rem Build files go to %TEMP% because OneDrive locks the folders inside this one.
python -m PyInstaller --noconfirm --onefile --windowed ^
  --name "HomeQueue" ^
  --icon "%~dp0ui\icon.ico" ^
  --add-data "%~dp0ui;ui" ^
  --distpath "%~dp0.." ^
  --workpath "%TEMP%\homequeue_build" ^
  --specpath "%TEMP%\homequeue_build" ^
  "%~dp0homequeue.py"
if errorlevel 1 goto failed
copy /Y "%~dp0ui\build_version.txt" "%~dp0..\app_version.txt" >nul
echo.
echo Done. Output: ..\HomeQueue.exe
pause
exit /b 0

:failed
echo Build failed.
pause
exit /b 1
