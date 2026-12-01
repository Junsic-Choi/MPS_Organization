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

Dim plant, startMonth, endMonth
plant = "1840"
startMonth = "2026.08"
endMonth = "2027.01"

If WScript.Arguments.Count >= 1 Then plant = Trim(WScript.Arguments(0))
If WScript.Arguments.Count >= 2 Then startMonth = Trim(WScript.Arguments(1))
If WScript.Arguments.Count >= 3 Then endMonth = Trim(WScript.Arguments(2))

session.findById("wnd[0]/tbar[0]/okcd").text = "/nZPPM6680"
session.findById("wnd[0]").sendVKey 0

session.findById("wnd[0]/usr/ctxtPA_WERKS").text = plant
session.findById("wnd[0]/usr/txtSO_EMONU-LOW").text = startMonth
session.findById("wnd[0]/usr/txtSO_EMONU-HIGH").text = endMonth
On Error Resume Next
session.findById("wnd[0]/usr/ctxtSO_VERID-LOW").text = ""
session.findById("wnd[0]/usr/ctxtSO_VERID-HIGH").text = ""
session.findById("wnd[0]/usr/ctxtSO_MATNR-LOW").text = ""
session.findById("wnd[0]/usr/ctxtSO_MATNR-HIGH").text = ""
On Error GoTo 0
WScript.StdOut.WriteLine "INPUT_DONE"
session.findById("wnd[0]").sendVKey 8

Dim grid, retry
Set grid = Nothing
For retry = 1 To 60
    Err.Clear
    On Error Resume Next
    Set grid = session.findById("wnd[0]/usr/cntlCC_CONTAINER_0100/shellcont/shell/shellcont/shell")
    If Err.Number = 0 And Not grid Is Nothing Then
        On Error GoTo 0
        Exit For
    End If
    WScript.Sleep 500
Next
On Error GoTo 0
If grid Is Nothing Then
    WScript.Echo "ERROR_NO_GRID: ZPPM6680 ALV Grid did not load within 30 seconds."
    WScript.Quit 5
End If

If grid.rowCount = 0 Then
    WScript.Echo "ERROR_ZERO_ROWS: ZPPM6680 Plant " & plant & " (" & startMonth & " ~ " & endMonth & ") has 0 planned orders."
    WScript.Quit 6
End If

' Export (XXL) runs separately via export_grid.vbs, serialized across sessions by sync_engine.js
WScript.StdOut.WriteLine "QUERY_DONE:" & grid.rowCount
WScript.Quit 0
