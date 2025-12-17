@echo off
setlocal

set DIST_DIR=%~dp0dist
set PACKAGE_DIR=%~dp0package
set LOG_DIR=%PACKAGE_DIR%\logs
set DATA_DIR=%PACKAGE_DIR%\timesheet_automation

echo Cleaning previous package...
if exist "%PACKAGE_DIR%" rd /s /q "%PACKAGE_DIR%"
mkdir "%PACKAGE_DIR%"
mkdir "%LOG_DIR%"
mkdir "%DATA_DIR%"

echo Copying executable...
copy "%DIST_DIR%\TimesheetAutomation.exe" "%PACKAGE_DIR%" >nul

echo Copying data files...
if exist "%~dp0timesheet_automation\employee_registry.json" copy "%~dp0timesheet_automation\employee_registry.json" "%DATA_DIR%" >nul
if exist "%~dp0timesheet_automation\employee_aliases.json" copy "%~dp0timesheet_automation\employee_aliases.json" "%DATA_DIR%" >nul
if exist "%~dp0VALID_SENDERS.csv" copy "%~dp0VALID_SENDERS.csv" "%PACKAGE_DIR%" >nul
if exist "%~dp0config.env" copy "%~dp0config.env" "%PACKAGE_DIR%" >nul
if exist "%~dp0config.env.example" copy "%~dp0config.env.example" "%PACKAGE_DIR%" >nul

echo Including documentation...
if exist "%~dp0INSTALLATION.md" copy "%~dp0INSTALLATION.md" "%PACKAGE_DIR%" >nul
if exist "%~dp0README.md" copy "%~dp0README.md" "%PACKAGE_DIR%" >nul

echo Creating rejected/log folders placeholders...
echo.>"%PACKAGE_DIR%\logs\README.txt"
echo Drop rejected files here during runtime>"%PACKAGE_DIR%\logs\README.txt"
echo.>"%PACKAGE_DIR%\rejected_placeholder.txt"

echo Package ready at %PACKAGE_DIR%
pause
endlocal
