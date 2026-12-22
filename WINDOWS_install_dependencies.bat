@echo off
setlocal
cd /d "%~dp0"

echo [*] Installing dependencies for Entra Logs Threat Hunt Assistant...

where py >nul 2>nul
if not errorlevel 1 (
    set "PYTHON=py -3"
) else (
    where python >nul 2>nul
    if errorlevel 1 (
        echo [ERROR] Python 3 was not found on PATH.
        echo Install Python 3 from https://www.python.org/downloads/windows/
        echo Select "Add python.exe to PATH" during installation.
        goto :fail
    )
    set "PYTHON=python"
)

%PYTHON% --version
if errorlevel 1 (
    echo [ERROR] Python 3 could not be started.
    goto :fail
)

%PYTHON% -m pip install --upgrade pandas openpyxl
if errorlevel 1 (
    echo [ERROR] Dependency installation failed.
    goto :fail
)

%PYTHON% -c "import pandas, openpyxl"
if errorlevel 1 (
    echo [ERROR] Dependencies were installed but could not be imported.
    goto :fail
)

echo.
echo [+] Installation complete.
echo [+] Run the application with: %PYTHON% ThreatHunt.py
pause
goto :end

:fail
echo.
echo [ERROR] Installation did not complete.
pause
exit /b 1

:end
exit /b 0