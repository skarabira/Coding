@echo off
setlocal
echo Starting Budget Management Assistant...

set "APP_DIR=%~dp0"
set "VENV_PY=%APP_DIR%.venv\Scripts\python.exe"

if exist "%VENV_PY%" (
	"%VENV_PY%" -m streamlit run "%APP_DIR%app.py"
	if not errorlevel 1 goto :end
)

where py >nul 2>nul
if not errorlevel 1 (
	py -3 -m streamlit run "%APP_DIR%app.py"
	if not errorlevel 1 goto :end
	py -m streamlit run "%APP_DIR%app.py"
	if not errorlevel 1 goto :end
)

set "FOUND_REAL_PY=0"
for /f "delims=" %%P in ('where python.exe 2^>nul') do (
	echo %%P | find /I "\WindowsApps\" >nul
	if errorlevel 1 (
		set "FOUND_REAL_PY=1"
		"%%P" -m streamlit run "%APP_DIR%app.py"
		if not errorlevel 1 goto :end
	)
)

echo.
if "%FOUND_REAL_PY%"=="0" (
	echo No usable Python runtime was found.
	echo Only Windows App Execution Alias entries may be present.
) else (
	echo A Python runtime was found, but app startup failed.
)
echo.
echo Quick fix:
echo 1^) Install Python 3.10+ from https://www.python.org/downloads/
echo 2^) During install, enable: Add python.exe to PATH
echo 3^) Open terminal in this folder and run:
echo    py -m venv .venv
echo    .\.venv\Scripts\activate
echo    python -m pip install -r requirements.txt
echo 4^) Run this file again.
echo.
echo If Windows App Execution Alias interferes, disable it in:
echo Settings ^> Apps ^> Advanced app settings ^> App execution aliases
echo and turn off python.exe / python3.exe aliases.
echo.

:end
pause
