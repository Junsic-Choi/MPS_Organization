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

Dim plant, beskz, sobsl, layoutRow, wareCtrl
plant = "1840"
beskz = "e"
sobsl = ""
layoutRow = 18
wareCtrl = ""

If WScript.Arguments.Count >= 1 Then plant = Trim(WScript.Arguments(0))
If WScript.Arguments.Count >= 2 Then beskz = Trim(WScript.Arguments(1))
If WScript.Arguments.Count >= 3 Then sobsl = Trim(WScript.Arguments(2))
If WScript.Arguments.Count >= 4 Then layoutRow = Trim(WScript.Arguments(3))
If WScript.Arguments.Count >= 5 Then wareCtrl = Trim(WScript.Arguments(4))

session.findById("wnd[0]/tbar[0]/okcd").text = "/nZPPR6470"
session.findById("wnd[0]").sendVKey 0

' Sales Doc multiple selection: delete all -> paste from clipboard (prepared by sync_engine.js) -> confirm
On Error Resume Next
session.findById("wnd[0]/usr/btn%_SO_VBELN_%_APP_%-VALU_PUSH").press
session.findById("wnd[1]/tbar[0]/btn[16]").press
session.findById("wnd[1]/tbar[0]/btn[24]").press
session.findById("wnd[1]/tbar[0]/btn[8]").press
On Error GoTo 0

If plant <> "" Then
    session.findById("wnd[0]/usr/ctxtSO_WERKS-LOW").text = plant
Else
    session.findById("wnd[0]/usr/ctxtSO_WERKS-LOW").text = ""
End If

If beskz <> "" Then
    session.findById("wnd[0]/usr/ctxtSO_BESKZ-LOW").text = beskz
Else
    session.findById("wnd[0]/usr/ctxtSO_BESKZ-LOW").text = ""
End If

If sobsl <> "" Then
    session.findById("wnd[0]/usr/ctxtSO_SOBSL-LOW").text = sobsl
Else
    session.findById("wnd[0]/usr/ctxtSO_SOBSL-LOW").text = ""
End If

' Warehouse Controller (SO_WARE)
If InStr(wareCtrl, ",") > 0 Then
    Dim arrWare
    arrWare = Split(wareCtrl, ",")

    On Error Resume Next
    session.findById("wnd[0]/usr/ctxtSO_WARE-LOW").text = ""
    session.findById("wnd[0]/usr/ctxtSO_WARE-HIGH").text = ""
    session.findById("wnd[0]/usr/txtSO_WARE-LOW").text = ""
    session.findById("wnd[0]/usr/txtSO_WARE-HIGH").text = ""
    On Error GoTo 0

    On Error Resume Next
    session.findById("wnd[0]/usr/btn%_SO_WARE_%_APP_%-VALU_PUSH").press
    session.findById("wnd[1]/tbar[0]/btn[16]").press
    Dim setDirectSuccess
    setDirectSuccess = False
    Err.Clear
    session.findById("wnd[1]/usr/tabsTAB_STRIP/tabpSIVA/ssubSCREEN_HEADER:SAPLALDB:3010/tblSAPLALDBSINGLE/ctxtRSCSEL_255-SLOW_I[1,0]").text = Trim(arrWare(0))
    If UBound(arrWare) >= 1 Then
        session.findById("wnd[1]/usr/tabsTAB_STRIP/tabpSIVA/ssubSCREEN_HEADER:SAPLALDB:3010/tblSAPLALDBSINGLE/ctxtRSCSEL_255-SLOW_I[1,1]").text = Trim(arrWare(1))
    End If
    If Err.Number = 0 Then setDirectSuccess = True
    Err.Clear

    If Not setDirectSuccess Then
        Dim wIdx, clipTxt
        clipTxt = ""
        For wIdx = 0 To UBound(arrWare)
            If Trim(arrWare(wIdx)) <> "" Then
                If clipTxt <> "" Then clipTxt = clipTxt & vbCrLf
                clipTxt = clipTxt & Trim(arrWare(wIdx))
            End If
        Next
        SetClipboard clipTxt
        session.findById("wnd[1]/tbar[0]/btn[24]").press
    End If

    session.findById("wnd[1]/tbar[0]/btn[8]").press
    On Error GoTo 0
ElseIf wareCtrl <> "" Then
    On Error Resume Next
    session.findById("wnd[0]/usr/ctxtSO_WARE-LOW").text = wareCtrl
    session.findById("wnd[0]/usr/ctxtSO_WARE-HIGH").text = ""
    If Err.Number <> 0 Then
        Err.Clear
        session.findById("wnd[0]/usr/txtSO_WARE-LOW").text = wareCtrl
        session.findById("wnd[0]/usr/txtSO_WARE-HIGH").text = ""
    End If
    On Error GoTo 0
Else
    On Error Resume Next
    session.findById("wnd[0]/usr/ctxtSO_WARE-LOW").text = ""
    session.findById("wnd[0]/usr/ctxtSO_WARE-HIGH").text = ""
    session.findById("wnd[0]/usr/txtSO_WARE-LOW").text = ""
    session.findById("wnd[0]/usr/txtSO_WARE-HIGH").text = ""
    On Error GoTo 0
End If

' Clipboard is no longer needed from here: sync_engine.js may hand it to the next parallel job
WScript.StdOut.WriteLine "INPUT_DONE"
session.findById("wnd[0]").sendVKey 8

Dim conShell, retryCon
Set conShell = Nothing
For retryCon = 1 To 60
    Err.Clear
    On Error Resume Next
    Set conShell = session.findById("wnd[0]/usr/cntlCON_S100/shellcont/shell")
    If Err.Number = 0 And Not conShell Is Nothing Then
        On Error GoTo 0
        Exit For
    End If

    Dim sbarText
    sbarText = ""
    sbarText = session.findById("wnd[0]/sbar").text
    ' Korean: ChrW(&HC5C6) & ChrW(&HC2B5) = eop-seup, ChrW(&HB370) & ChrW(&HC774) & ChrW(&HD130) = data
    Dim noDataKorean
    noDataKorean = (InStr(sbarText, ChrW(&HC5C6) & ChrW(&HC2B5)) > 0) Or (InStr(sbarText, ChrW(&HB370) & ChrW(&HC774) & ChrW(&HD130)) > 0)
    If noDataKorean Or InStr(sbarText, "No data") > 0 Or InStr(sbarText, "not found") > 0 Then
        WScript.Echo "INFO_ZERO_ROWS: " & sbarText
        WScript.Quit 0
    End If
    ' SAP memory dump (TSV_TNEW_PAGE_ALLOC_FAILED): too many orders in one query -> sync_engine.js splits the batch
    Dim wndTitle
    wndTitle = ""
    wndTitle = LCase(session.findById("wnd[0]").Text)
    If InStr(sbarText, "storage space") > 0 Or InStr(sbarText, "TSV_TNEW") > 0 Or InStr(wndTitle, "runtime error") > 0 Then
        WScript.Echo "ERROR_SAP_MEMORY: " & sbarText
        WScript.Quit 7
    End If
    WScript.Sleep 500
Next
On Error GoTo 0
If conShell Is Nothing Then
    WScript.Echo "ERROR_NO_GRID: ZPPR6470 Grid container did not load within 30 seconds."
    WScript.Quit 5
End If

conShell.pressToolbarButton "&MB_VARIANT"
session.findById("wnd[1]/usr/ssubD0500_SUBSCREEN:SAPLSLVC_DIALOG:0501/cntlG51_CONTAINER/shellcont/shell").setCurrentCell CInt(layoutRow), "TEXT"
session.findById("wnd[1]/usr/ssubD0500_SUBSCREEN:SAPLSLVC_DIALOG:0501/cntlG51_CONTAINER/shellcont/shell").selectedRows = CStr(layoutRow)
session.findById("wnd[1]/usr/ssubD0500_SUBSCREEN:SAPLSLVC_DIALOG:0501/cntlG51_CONTAINER/shellcont/shell").clickCurrentCell

If conShell.rowCount = 0 Then
    WScript.Echo "INFO_ZERO_ROWS: ZPPR6470 Plant " & plant & " has 0 component requirement rows."
    WScript.Quit 0
End If

' Export (XXL) runs separately via export_grid.vbs, serialized across sessions by sync_engine.js
WScript.StdOut.WriteLine "QUERY_DONE:" & conShell.rowCount
WScript.Quit 0

Sub SetClipboard(txt)
    Dim oExec
    On Error Resume Next
    Set oExec = CreateObject("WScript.Shell").Exec("clip")
    If Err.Number = 0 Then
        oExec.StdIn.Write txt
        oExec.StdIn.Close
        Do While oExec.Status = 0
            WScript.Sleep 50
        Loop
    End If
    On Error GoTo 0
End Sub
