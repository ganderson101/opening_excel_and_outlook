' ===========================================================================
'  CREATE_DEMO_WORKBOOK.VBS
'  -------------------------
'  SETUP SCRIPT - Run this ONCE to create the demo workbook with a macro.
'
'  This creates "demo_workbook.xlsm" in the same folder, with a VBA macro
'  called "DemoMacro" inside Module1. This lets you test the full pipeline
'  without needing to manually create a workbook.
'
'  HOW TO RUN:
'    Double-click this file, or run:  cscript create_demo_workbook.vbs
'
'  PREREQUISITE:
'    You MUST enable "Trust access to the VBA project object model" in Excel:
'      1. Open Excel
'      2. File > Options > Trust Center > Trust Center Settings
'      3. Macro Settings > Check "Trust access to the VBA project object model"
'      4. Click OK, close Excel, then run this script
' ===========================================================================

Option Explicit

Dim xlApp, wb, vbProj, vbMod
Dim savePath, scriptDir
Dim fso

Set fso = CreateObject("Scripting.FileSystemObject")

' --- Figure out where this script lives, and save the workbook there ---
scriptDir = fso.GetParentFolderName(WScript.ScriptFullName)
savePath = scriptDir & "\demo_workbook.xlsm"

WScript.Echo "Creating demo workbook at:"
WScript.Echo "  " & savePath
WScript.Echo ""

' --- Create a new Excel instance ---
Set xlApp = CreateObject("Excel.Application")
xlApp.Visible = False
xlApp.DisplayAlerts = False

' --- Create a new workbook ---
Set wb = xlApp.Workbooks.Add

' --- Put some demo data in Sheet1 ---
With wb.Worksheets(1)
    .Name = "DemoSheet"
    .Range("A1").Value = "Demo Workbook"
    .Range("A1").Font.Bold = True
    .Range("A1").Font.Size = 16
    .Range("A3").Value = "This workbook was created by create_demo_workbook.vbs"
    .Range("A4").Value = "The macro 'DemoMacro' will write a timestamp below:"
    .Range("A5").Value = ""
    .Range("A7").Value = "Status:"
    .Range("B7").Value = "Waiting for macro to run..."
    .Columns("A:B").AutoFit
End With

' --- Add a VBA module with the demo macro ---
WScript.Echo "Adding VBA macro module..."

On Error Resume Next
Set vbProj = wb.VBProject
If Err.Number <> 0 Then
    WScript.Echo ""
    WScript.Echo "ERROR: Cannot access VBA project!"
    WScript.Echo ""
    WScript.Echo "You need to enable programmatic access to VBA:"
    WScript.Echo "  1. Open Excel"
    WScript.Echo "  2. File > Options > Trust Center > Trust Center Settings"
    WScript.Echo "  3. Macro Settings"
    WScript.Echo "  4. Check 'Trust access to the VBA project object model'"
    WScript.Echo "  5. Click OK, close Excel, and run this script again"
    wb.Close False
    xlApp.Quit
    WScript.Quit 1
End If
On Error GoTo 0

Set vbMod = vbProj.VBComponents.Add(1)  ' 1 = vbext_ct_StdModule
vbMod.Name = "Module1"

' --- The actual VBA macro code that will be embedded in the workbook ---
Dim macroCode
macroCode = "Sub DemoMacro()" & vbNewLine & _
            "    ' ================================================" & vbNewLine & _
            "    ' This macro was created by the automation pipeline" & vbNewLine & _
            "    ' It proves that the full chain works:" & vbNewLine & _
            "    '   main.bat > open_excel.bat > excel_macro.vbs > THIS MACRO" & vbNewLine & _
            "    ' ================================================" & vbNewLine & _
            "    " & vbNewLine & _
            "    Dim ws As Worksheet" & vbNewLine & _
            "    Set ws = ThisWorkbook.Worksheets(""DemoSheet"")" & vbNewLine & _
            "    " & vbNewLine & _
            "    ' Write a timestamp to prove the macro ran" & vbNewLine & _
            "    ws.Range(""A5"").Value = ""Macro ran at: "" & Format(Now, ""yyyy-mm-dd hh:nn:ss"")" & vbNewLine & _
            "    ws.Range(""A5"").Font.Color = RGB(0, 128, 0)" & vbNewLine & _
            "    ws.Range(""A5"").Font.Bold = True" & vbNewLine & _
            "    " & vbNewLine & _
            "    ws.Range(""B7"").Value = ""SUCCESS - Macro executed!""" & vbNewLine & _
            "    ws.Range(""B7"").Font.Color = RGB(0, 128, 0)" & vbNewLine & _
            "    ws.Range(""B7"").Font.Bold = True" & vbNewLine & _
            "    " & vbNewLine & _
            "    ' Show a message box as visible proof" & vbNewLine & _
            "    MsgBox ""DemoMacro ran successfully!"" & vbNewLine & _" & vbNewLine & _
            "           ""Timestamp written to cell A5."" & vbNewLine & _" & vbNewLine & _
            "           vbNewLine & ""The full automation pipeline is working!"", _" & vbNewLine & _
            "           vbInformation, ""Automation Success""" & vbNewLine & _
            "End Sub"

vbMod.CodeModule.AddFromString macroCode

' --- Save as .xlsm (macro-enabled workbook) ---
'     52 = xlOpenXMLWorkbookMacroEnabled (.xlsm)
wb.SaveAs savePath, 52

WScript.Echo "VBA macro added: Module1.DemoMacro"
WScript.Echo ""

' --- Cleanup ---
wb.Close False
xlApp.Quit
Set vbMod = Nothing
Set vbProj = Nothing
Set wb = Nothing
Set xlApp = Nothing
Set fso = Nothing

WScript.Echo "Demo workbook created successfully!"
WScript.Echo ""
WScript.Echo "You can now run main.bat to test the full pipeline."
WScript.Echo ""
WScript.Echo "What it will do:"
WScript.Echo "  1. Open Outlook and show a draft email"
WScript.Echo "  2. Open Excel"
WScript.Echo "  3. Open demo_workbook.xlsm and run DemoMacro"
WScript.Echo "  4. DemoMacro writes a timestamp and shows a message box"
