@echo off
REM ============================================================================
REM  MAIN.BAT - Master Orchestrator
REM  --------------------------------
REM  This is the SINGLE bat file you run. It does three things in order:
REM    1. Opens Outlook and runs VBS code inside it
REM    2. Calls a separate bat file that opens Excel in a specific environment
REM    3. Once Excel is open, runs a macro inside a specific workbook
REM
REM  HOW TO USE:
REM    - Double-click this file, or run it from a command prompt
REM    - Make sure you've configured the paths in each file (search for TODO)
REM ============================================================================

echo.
echo ============================================================
echo   MASTER ORCHESTRATOR - Starting automation pipeline
echo ============================================================
echo.

REM --------------------------------------------------------------------------
REM  STEP 1: OUTLOOK
REM  - Launches the VBS script that opens Outlook and runs code inside it
REM  - "cscript" runs VBS from the command line (no popups)
REM  - "//nologo" suppresses the "Microsoft (R) Windows Script Host" banner
REM --------------------------------------------------------------------------
echo [STEP 1] Opening Outlook and running VBS code...
echo.

cscript //nologo "%~dp0outlook_script.vbs"

REM Check if the VBS script succeeded (errorlevel 0 = success)
if %errorlevel% neq 0 (
    echo [ERROR] Outlook VBS script failed with error code %errorlevel%
    echo         Check outlook_script.vbs for issues.
    pause
    exit /b 1
)

echo [STEP 1] Outlook script completed successfully.
echo.

REM --------------------------------------------------------------------------
REM  STEP 2: OPEN EXCEL IN A SPECIFIC ENVIRONMENT
REM  - Calls the separate bat file that sets up the environment and opens Excel
REM  - "CALL" is important: without it, this script would STOP here and never
REM    reach Step 3. CALL ensures control returns to this script afterward.
REM --------------------------------------------------------------------------
echo [STEP 2] Opening Excel in the configured environment...
echo.

CALL "%~dp0setup_excel_env.bat"

if %errorlevel% neq 0 (
    echo [ERROR] setup_excel_env.bat failed with error code %errorlevel%
    pause
    exit /b 1
)

echo [STEP 2] Excel environment setup completed.
echo.

REM --------------------------------------------------------------------------
REM  STEP 3: OPEN THE WORKBOOK AND RUN THE MACRO
REM  - The VBS script creates Excel via COM, makes it visible, opens the
REM    target workbook, and runs the macro. No separate wait needed since
REM    the VBS script handles everything directly.
REM --------------------------------------------------------------------------
echo [STEP 3] Creating Excel, opening workbook, and running macro...
echo.

cscript //nologo "%~dp0excel_macro.vbs"

if %errorlevel% neq 0 (
    echo [ERROR] Excel macro script failed with error code %errorlevel%
    echo         Check excel_macro.vbs for issues.
    pause
    exit /b 1
)

echo.
echo ============================================================
echo   ALL STEPS COMPLETED SUCCESSFULLY
echo ============================================================
echo.

pause
