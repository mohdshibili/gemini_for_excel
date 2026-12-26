@echo off
setlocal
pushd "%~dp0"
where node >nul 2>nul
if errorlevel 1 (
  echo Install Node.js LTS from https://nodejs.org/ then run this file again.
  goto failed
)
node -e "const [major,minor]=process.versions.node.split('.').map(Number);if(major<22 || (major===22 && minor<12)){console.error('Node.js 22.12 or newer is required.');process.exit(1)}"
if errorlevel 1 goto failed
echo Installing Gemini for Excel dependencies...
call npm ci
if errorlevel 1 goto failed
echo Installing the localhost certificate. Accept the Windows trust prompt to use it in Excel.
call npm run certs
if errorlevel 1 goto failed
echo.
echo Setup complete. Next, run 2-Start-Windows.cmd and leave its window open.
echo Then run 3-Add-to-Excel-Windows.cmd.
popd
pause
exit /b 0
:failed
echo Setup did not finish. Review the error above and see START-HERE.md.
popd
pause
exit /b 1
