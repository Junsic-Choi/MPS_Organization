Option Explicit
Dim SapGuiAuto, application, connection, session, wshEnv, sesArg, exportDir, exportFile
Set wshEnv = CreateObject("WScript.Shell").Environment("PROCESS")
sesArg = Trim(wshEnv("SAP_SES"))
exportDir = Trim(wshEnv("SAP_EXPORT_DIR"))
exportFile = Trim(wshEnv("SAP_EXPORT_FILE"))
If exportDir = "" Then exportDir = CreateObject("WScript.Shell").ExpandEnvironmentStrings("%USERPROFILE%") & "\Documents\SAP\SAP GUI"
If exportFile = "" Then exportFile = "export_" & Year(Now) & Right("0" & Month(Now), 2) & Right("0" & Day(Now), 2) & "_" & Right("0" & Hour(Now), 2) & Right("0" & Minute(Now), 2) & Right("0" & Second(Now), 2) & "_" & Replace(CStr(Int(Timer * 10)), ".", "") & ".MHTML"

On Error Resume Next
Set SapGuiAuto = GetObject("SAPGUI")
If Err.Number <> 0 Or SapGuiAuto Is Nothing Then
    WScript.Echo "ERROR_NO_SAPGUI: SAP Logon is not running. Please launch SAP Logon first."
    WScript.Quit 1
End If

Set application = SapGuiAuto.GetScriptingEngine
If Err.Number <> 0 Or application Is Nothing Then
    WScript.Echo "ERROR_NO_SCRIPTING: SAP GUI Scripting is disabled. Please enable scripting in SAP options."
    WScript.Quit 2
End If

If application.Children.Count = 0 Then
    WScript.Echo "ERROR_NO_CONNECTION: No active SAP connection. Please log in to your SAP system."
    WScript.Quit 3
End If

Set connection = application.Children(0)
' Use the first connection that has session windows (a logged-off connection can remain as an empty con[0])
Dim connIdx_
For connIdx_ = 0 To application.Children.Count - 1
    If application.Children.ElementAt(connIdx_).Children.Count > 0 Then
        Set connection = application.Children.ElementAt(connIdx_)
        Exit For
    End If
Next
If connection.Children.Count = 0 Then
    WScript.Echo "ERROR_NO_SESSION: No open SAP session window found."
    WScript.Quit 4
End If

Set session = Nothing
If sesArg <> "" Then
    Err.Clear
    Set session = application.findById(connection.Id & "/ses[" & sesArg & "]")
    If Err.Number <> 0 Or session Is Nothing Then
        WScript.Echo "ERROR_NO_SESSION: SAP session ses[" & sesArg & "] not found."
        WScript.Quit 4
    End If
Else
    Set session = connection.Children(0)
End If
If IsObject(WScript) Then
    WScript.ConnectObject session,     "on"
    WScript.ConnectObject application, "on"
End If
On Error GoTo 0

On Error Resume Next
session.findById("wnd[0]").maximize
' Close leftover popups from a previous run (replaces separate return_home.vbs calls)
Dim popRetry
For popRetry = 1 To 3
    Err.Clear
    session.findById("wnd[1]/tbar[0]/btn[12]").press
    If Err.Number <> 0 Then Exit For
Next
On Error GoTo 0

Dim gridId, grid
gridId = Trim(wshEnv("SAP_GRID_ID"))
Set grid = Nothing
On Error Resume Next
Set grid = session.findById(gridId)
On Error GoTo 0
If grid Is Nothing Then
    WScript.Echo "ERROR_NO_GRID: result grid not found (" & gridId & ")"
    WScript.Quit 5
End If

grid.currentCellRow = 1
grid.contextMenu
grid.selectContextMenuItem "&XXL"

HandleExportPopups

WScript.Echo "SUCCESS: exported -> " & exportFile
WScript.Quit 0

Sub HandleExportPopups()
    Dim loopCount, wnd, handled, idle
    handled = 0
    idle = 0
    For loopCount = 1 To 240
        WScript.Sleep 500
        On Error Resume Next
        Err.Clear
        Set wnd = Nothing
        Set wnd = session.findById("wnd[1]")
        If Err.Number = 0 And Not wnd Is Nothing Then
            idle = 0
            handled = handled + 1
            Err.Clear
            wnd.findById("usr/ctxtDY_PATH").text = exportDir
            Err.Clear
            wnd.findById("usr/ctxtDY_FILENAME").text = exportFile
            Err.Clear
            wnd.findById("tbar[0]/btn[11]").press
            If Err.Number <> 0 Then
                Err.Clear
                wnd.findById("tbar[0]/btn[8]").press
                If Err.Number <> 0 Then
                    Err.Clear
                    wnd.findById("tbar[0]/btn[0]").press
                End If
            End If
        Else
            idle = idle + 1
            If handled > 0 And idle >= 4 Then
                On Error GoTo 0
                Exit Sub
            End If
            If handled = 0 And idle >= 10 Then
                On Error GoTo 0
                Exit Sub
            End If
        End If
        On Error GoTo 0
    Next
End Sub
