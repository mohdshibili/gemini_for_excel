@echo off
setlocal
pushd "%~dp0"
if not exist "node_modules\.bin\office-addin-debugging.cmd" (
  echo Run 1-Setup-Windows.cmd first.
  goto failed
)
set "HOST=127.0.0.1"
set "PORT=3000"
set "HTTPS=true"
echo Keep 2-Start-Windows.cmd running while this opens desktop Excel.
call npm run sideload
if errorlevel 1 goto failed
echo In Excel, choose Home - Gemini, then enter your Gemini API key in Settings.
popd
pause
exit /b 0
:failed
echo The add-in could not be registered. Confirm that desktop Excel is installed.
echo For Excel on the web, upload manifest.xml using the steps in START-HERE.md.
popd
pause
exit /b 1
