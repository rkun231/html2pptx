@echo off
setlocal
where py >nul 2>nul && (set PY=py) || (set PY=python)
if "%~1"=="" (
  echo Drag and drop HTML file^(s^) or a folder onto convert.bat
  pause
  exit /b
)
%PY% -c "import playwright, pptx, PIL" >nul 2>nul
if errorlevel 1 (
  echo Installing required packages for the first time...
  %PY% -m pip install --upgrade python-pptx playwright pillow
  if errorlevel 1 (
    echo.
    echo [!] Package install failed. Please send a screenshot of this window.
    pause
    exit /b 1
  )
  echo.
)
%PY% "%~dp0html2pptx.py" %*
pause
