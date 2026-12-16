@echo off
:: Usage: run.bat <input.xlsm> <tracker.xlsx>
::   e.g. run.bat "C:\HNM\Input.xlsx" "C:\HNM\HNM_Meesho_Tracking.xlsx"
if "%~1"=="" (
    echo Usage: run.bat ^<input.xlsm^> ^<tracker.xlsx^>
    exit /b 1
)
if "%~2"=="" (
    echo Usage: run.bat ^<input.xlsm^> ^<tracker.xlsx^>
    exit /b 1
)
set "JAR=%~dp0MeeshoTracker.jar"
java -jar "%JAR%" "%~1" "%~2"
