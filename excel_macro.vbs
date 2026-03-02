' ===========================================================================
'  EXCEL_MACRO.VBS
'  ----------------
'  This script does three things:
'    1. Creates an Excel instance via COM (CreateObject)
'    2. Opens a specific workbook (.xlsm file with macros)
'    3. Runs a macro inside that workbook
'
'  WHY CreateObject instead of GetObject:
'    On many systems, GetObject(, "Excel.Application") fails with error 429
'    even when Excel is running. CreateObject is reliable and gives us a
'    fresh Excel instance we fully control. It's also made visible so the
'    user can see what's happening.
'
'  NOTE: open_excel.bat sets up environment variables BEFORE this script
'  runs (same process context via CALL in main.bat), so those env vars
'  are available when Excel starts here.
'
'  TODO: Change the WORKBOOK_PATH and MACRO_NAME constants below.
' ===========================================================================

Option Explicit

' ===========================================================================
'  CONFIGURATION - CHANGE THESE TO MATCH YOUR SETUP
' ===========================================================================

' --- Full path to the Excel workbook that contains the macro ---
' --- Must be a .xlsm (macro-enabled) or .xlsb file ---
Const WORKBOOK_PATH = "C:\Users\G\Documents\Python_Scripts\GenAI\opening_excel_and_outlook\demo_workbook.xlsm"

' --- Name of the macro to run ---
' --- Format: "WorkbookName!ModuleName.MacroName" or just "MacroName" ---
' --- If the macro is in a standard module, just use the macro name ---
Const MACRO_NAME = "demo_workbook.xlsm!Module1.DemoMacro"

' ===========================================================================
'  SECTION 1: Create Excel via COM
' ===========================================================================
Dim xlApp

WScript.Echo "[Excel Macro] Creating Excel instance via COM..."

On Error Resume Next
Set xlApp = CreateObject("Excel.Application")
If Err.Number <> 0 Then
    WScript.Echo "[Excel Macro] ERROR: Could not create Excel (" & Err.Number & "): " & Err.Description
    WScript.Echo "[Excel Macro] Is Microsoft Excel installed?"
    WScript.Quit 1
End If
On Error GoTo 0

' --- Make Excel visible so you can see what's happening ---
xlApp.Visible = True
xlApp.DisplayAlerts = True

WScript.Echo "[Excel Macro] Excel started (version " & xlApp.Version & ")."

' ===========================================================================
'  SECTION 2: Open the workbook
' ===========================================================================
WScript.Echo "[Excel Macro] Opening workbook: " & WORKBOOK_PATH

' --- Check if the file exists first ---
Dim fso
Set fso = CreateObject("Scripting.FileSystemObject")

If Not fso.FileExists(WORKBOOK_PATH) Then
    WScript.Echo "[Excel Macro] ERROR: Workbook not found at:"
    WScript.Echo "             " & WORKBOOK_PATH
    WScript.Echo "[Excel Macro] Please check the WORKBOOK_PATH constant."
    WScript.Quit 1
End If

' --- Open the workbook ---
'     UpdateLinks = 0 (don't update links)
'     ReadOnly = False
Dim wb
On Error Resume Next
Set wb = xlApp.Workbooks.Open(WORKBOOK_PATH, 0, False)
On Error GoTo 0

If Not IsObject(wb) Then
    WScript.Echo "[Excel Macro] ERROR: Could not open the workbook."
    WScript.Echo "[Excel Macro] The file may be corrupted or password-protected."
    WScript.Quit 1
End If

WScript.Echo "[Excel Macro] Workbook opened: " & wb.Name

' --- Make Excel visible so you can see what's happening ---
xlApp.Visible = True

' --- Brief pause to let workbook fully load (add-ins, etc.) ---
WScript.Sleep 2000

' ===========================================================================
'  SECTION 3: Run the macro
' ===========================================================================
WScript.Echo "[Excel Macro] Running macro: " & MACRO_NAME

On Error Resume Next
xlApp.Run MACRO_NAME
Dim runError
runError = Err.Number
Dim runDesc
runDesc = Err.Description
On Error GoTo 0

If runError <> 0 Then
    WScript.Echo "[Excel Macro] ERROR running macro (error " & runError & "): " & runDesc
    WScript.Echo ""
    WScript.Echo "[Excel Macro] TROUBLESHOOTING:"
    WScript.Echo "  1. Is the macro name correct? Currently set to: " & MACRO_NAME
    WScript.Echo "  2. Open the workbook in Excel, press Alt+F8, and verify the macro name"
    WScript.Echo "  3. Check macro security: File > Options > Trust Center > Macro Settings"
    WScript.Echo "  4. Try enabling 'Trust access to the VBA project object model'"
    WScript.Quit 1
End If

WScript.Echo "[Excel Macro] Macro executed successfully!"

' ===========================================================================
'  SECTION 4: CLEANUP
'  ------------------
'  We do NOT close the workbook or Excel here, so you can see the results.
'  Uncomment the lines below if you want auto-cleanup.
' ===========================================================================

' --- Uncomment to save and close the workbook after the macro runs ---
' wb.Save
' wb.Close False

' --- Uncomment to quit Excel entirely ---
' xlApp.Quit

Set wb = Nothing
Set xlApp = Nothing
Set fso = Nothing

WScript.Echo "[Excel Macro] Script completed. Workbook left open for review."
WScript.Quit 0
