@echo off
setlocal
pushd "%~dp0"
if not exist "node_modules\.bin\tsx.cmd" (
  echo Run 1-Setup-Windows.cmd first.
  goto failed
)
if not exist "dist\index.html" (
  echo The built app is missing. Run npm run build in this folder first.
  goto failed
)
set "HOST=127.0.0.1"
set "PORT=3000"
set "HTTPS=true"
echo Starting Gemini for Excel at https://localhost:3000
echo Keep this window open while using the add-in. Press Ctrl+C to stop it.
call npm start
if errorlevel 1 goto failed
popd
exit /b 0
:failed
echo The server could not start. See the message above and START-HERE.md.
popd
pause
exit /b 1
