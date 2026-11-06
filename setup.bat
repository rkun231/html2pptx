@echo off
setlocal
where py >nul 2>nul && (set PY=py) || (set PY=python)
echo Installing python-pptx, playwright, pillow ...
%PY% -m pip install --upgrade python-pptx playwright pillow
if errorlevel 1 (
  echo.
  echo [!] Install failed. Is Python installed with "Add to PATH" checked?
  pause
  exit /b 1
)
echo.
echo Done! Drag an HTML file onto convert.bat to make a PPTX.
echo (Edge/Chrome on this PC is used. If it says no browser, run: %PY% -m playwright install chromium)
pause
