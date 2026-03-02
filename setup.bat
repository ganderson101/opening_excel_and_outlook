@echo off
REM ============================================================================
REM  SETUP.BAT - First-Time Setup
REM  ------------------------------
REM  Run this ONCE before running main.bat for the first time.
REM  It creates the demo Excel workbook with the test macro inside it.
REM
REM  PREREQUISITE: 
REM    Enable "Trust access to the VBA project object model" in Excel:
REM      1. Open Excel manually
REM      2. File > Options > Trust Center > Trust Center Settings
REM      3. Macro Settings > Check "Trust access to the VBA project object model"
REM      4. Also set to "Enable all macros" (or at least "Disable with notification")
REM      5. Click OK, close Excel
REM      6. NOW run this setup.bat
REM ============================================================================

echo.
echo ============================================================
echo   FIRST-TIME SETUP
echo ============================================================
echo.
echo This will create the demo Excel workbook with a test macro.
echo.
echo PREREQUISITE: You must first enable VBA project access in Excel:
echo   1. Open Excel
echo   2. File ^> Options ^> Trust Center ^> Trust Center Settings
echo   3. Macro Settings ^> Check "Trust access to the VBA project object model"
echo   4. Click OK and close Excel
echo.
pause

echo.
echo Creating demo workbook...
echo.

cscript //nologo "%~dp0create_demo_workbook.vbs"

if %errorlevel% neq 0 (
    echo.
    echo [ERROR] Failed to create the demo workbook.
    echo         Did you enable VBA project access? See instructions above.
    pause
    exit /b 1
)

echo.
echo ============================================================
echo   SETUP COMPLETE! You can now run main.bat
echo ============================================================
echo.

pause
