' ===========================================================================
'  OUTLOOK_SCRIPT.VBS
'  -------------------
'  This script does two things:
'    1. Opens Outlook (or connects to it if it's already running)
'    2. Runs your custom VBS code using that Outlook instance
'
'  STRATEGY (more reliable than CreateObject):
'    - First tries GetObject() to connect to already-running Outlook
'    - If Outlook isn't running, launches it via WshShell.Run (non-blocking)
'    - Then retries GetObject() in a loop until Outlook is ready
'    - This avoids the COM "CreateObject" hang on machines that need
'      profile setup or show first-time dialogs
'
'  TODO: Replace the demo code in the "YOUR CUSTOM CODE HERE" section
'        with whatever you actually need to do in Outlook.
' ===========================================================================

Option Explicit

' ------- CONFIGURATION -------
' Maximum seconds to wait for Outlook to start up and become available
Const MAX_WAIT_SECONDS = 60

' Path to Outlook - change this if yours is in a different location
' Leave empty to use the default "outlook.exe" (works if Office is in PATH)
Const OUTLOOK_PATH = "C:\Program Files\Microsoft Office\root\Office16\OUTLOOK.EXE"

' ------- VARIABLES -------
Dim olApp           ' The Outlook Application object
Dim olNamespace     ' The MAPI namespace (for accessing folders, etc.)
Dim oShell          ' WScript.Shell for launching Outlook
Dim waitCount       ' Counter for retry loop

' ===========================================================================
'  SECTION 1: Get or Launch Outlook, then connect via COM
'
'  NOTE: On many systems, GetObject(, "Outlook.Application") does NOT work
'  even when Outlook is running (error 429). However, CreateObject works:
'    - If Outlook is running: CreateObject connects to the existing instance
'    - If Outlook is NOT running: CreateObject starts it (but can be slow)
'
'  Strategy:
'    1. Launch Outlook via Shell if it's not already a running process
'    2. Wait until the OUTLOOK.EXE process appears
'    3. Then use CreateObject to get a COM handle (fast when already running)
' ===========================================================================
WScript.Echo "[Outlook] Checking if Outlook is already running..."

' --- Step 1A: Check if Outlook is already running as a process ---
Dim oWMI, colProcs
Set oWMI = GetObject("winmgmts:\\.\root\cimv2")
Set colProcs = oWMI.ExecQuery("SELECT * FROM Win32_Process WHERE Name='OUTLOOK.EXE'")

If colProcs.Count = 0 Then
    ' --- Step 1B: Outlook is NOT running. Launch it via Shell. ---
    WScript.Echo "[Outlook] Outlook is not running. Launching it..."
    
    Set oShell = CreateObject("WScript.Shell")
    oShell.Run """" & OUTLOOK_PATH & """", 1, False   ' 1=normal window, False=don't wait
    Set oShell = Nothing
    
    WScript.Echo "[Outlook] Launch command sent. Waiting for Outlook to start..."
    
    ' --- Step 1C: Wait until OUTLOOK.EXE appears as a running process ---
    waitCount = 0
    Do
        WScript.Sleep 2000  ' Wait 2 seconds between checks
        waitCount = waitCount + 2
        
        Set colProcs = oWMI.ExecQuery("SELECT * FROM Win32_Process WHERE Name='OUTLOOK.EXE'")
        
        If colProcs.Count > 0 Then
            WScript.Echo "[Outlook] Outlook process detected after ~" & waitCount & " seconds."
            ' Give it a few more seconds to fully initialize its COM server
            WScript.Echo "[Outlook] Giving Outlook a moment to fully load..."
            WScript.Sleep 5000
            Exit Do
        End If
        
        WScript.Echo "[Outlook] Still waiting for Outlook process... (" & waitCount & "s)"
        
        If waitCount >= MAX_WAIT_SECONDS Then
            WScript.Echo "[Outlook] ERROR: Outlook process did not start after " & MAX_WAIT_SECONDS & " seconds."
            WScript.Quit 1
        End If
    Loop
Else
    WScript.Echo "[Outlook] Outlook is already running (found " & colProcs.Count & " process(es))."
End If

Set colProcs = Nothing
Set oWMI = Nothing

' --- Step 1D: Connect via CreateObject ---
' CreateObject("Outlook.Application") connects to the running instance.
' (GetObject doesn't work reliably on many systems, so we avoid it.)
WScript.Echo "[Outlook] Connecting to Outlook via COM..."

On Error Resume Next
Set olApp = CreateObject("Outlook.Application")
If Err.Number <> 0 Then
    WScript.Echo "[Outlook] ERROR: CreateObject failed (" & Err.Number & "): " & Err.Description
    WScript.Quit 1
End If
On Error GoTo 0

WScript.Echo "[Outlook] Connected to Outlook (version " & olApp.Version & ")."

' --- Step 1E: Get the MAPI namespace ---
On Error Resume Next
Set olNamespace = olApp.GetNamespace("MAPI")
If Err.Number <> 0 Then
    WScript.Echo "[Outlook] Warning: Could not get MAPI namespace (" & Err.Description & ")"
    Err.Clear
End If
On Error GoTo 0

If IsObject(olNamespace) Then
    WScript.Echo "[Outlook] MAPI namespace acquired."
    ' Try to show the current user
    On Error Resume Next
    Dim currentUser
    currentUser = olNamespace.CurrentUser
    If Len(currentUser) > 0 Then
        WScript.Echo "[Outlook] Current user: " & currentUser
    End If
    If Err.Number <> 0 Then Err.Clear
    On Error GoTo 0
End If

' ===========================================================================
'  SECTION 2: YOUR CUSTOM OUTLOOK CODE HERE
'  -----------------------------------------
'  Below are DEMO examples. Replace or modify these with your actual tasks.
'  I've included the most common Outlook automation patterns:
'    - Example A: Display inbox count
'    - Example B: Create and display a draft email (does NOT send it)
'    - Example C: How to run an Outlook VBA macro (commented out)
' ===========================================================================

' ---- Example A: Display inbox info ----
On Error Resume Next
Dim inbox
If IsObject(olNamespace) Then
    Set inbox = olNamespace.GetDefaultFolder(6)  ' 6 = olFolderInbox
End If
If Err.Number = 0 And IsObject(inbox) Then
    WScript.Echo "[Outlook] Inbox folder: " & inbox.Name
    WScript.Echo "[Outlook] Unread items: " & inbox.UnReadItemCount
    WScript.Echo "[Outlook] Total items:  " & inbox.Items.Count
Else
    WScript.Echo "[Outlook] Could not access inbox (Outlook may still be syncing) - skipping."
    Err.Clear
End If
On Error GoTo 0

' ---- Example B: Create a draft email (just displays it, does NOT send) ----
WScript.Echo "[Outlook] Creating a demo draft email..."

On Error Resume Next
Dim olMail
Set olMail = olApp.CreateItem(0)  ' 0 = olMailItem

If IsObject(olMail) Then
    With olMail
        .To = "someone@example.com"              ' TODO: Change this to a real address
        .Subject = "Automated Test Email"
        .Body = "This email was created by outlook_script.vbs" & vbNewLine & _
                "Date: " & Now()
        
        ' .Send          ' <-- UNCOMMENT THIS LINE to actually send the email
        ' .Save          ' <-- UNCOMMENT THIS LINE to save as draft without displaying
        .Display         ' This just shows the email on screen (safe for testing)
    End With
    WScript.Echo "[Outlook] Draft email created and displayed."
Else
    WScript.Echo "[Outlook] Could not create mail item (" & Err.Description & ")"
    Err.Clear
End If
On Error GoTo 0

' ---- Example C: Run an Outlook VBA macro (if you have one in Outlook) ----
'  NOTE: This requires that Outlook has the macro available and that
'        macro security settings allow programmatic access.
'
'  Uncomment and modify the line below to call a macro:
'
'  olApp.Session.Application.Run "Project1.Module1.YourMacroName"
'
'  If you get a security error, you may need to:
'    1. Open Outlook > File > Options > Trust Center > Trust Center Settings
'    2. Under Macro Settings, set to "Enable all macros" (or sign your macro)
'    3. Under Programmatic Access, allow access

' ===========================================================================
'  SECTION 3: CLEANUP
' ===========================================================================
Set olMail = Nothing
Set inbox = Nothing
Set olNamespace = Nothing
Set olApp = Nothing

WScript.Echo "[Outlook] Script completed successfully."
WScript.Quit 0
