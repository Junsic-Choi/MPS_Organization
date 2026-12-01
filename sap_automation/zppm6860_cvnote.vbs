' ZPPM6860_1 (Production & Shipment Status Management) - CV Note reader (READ ONLY)
' - Sales Orders are pasted from the clipboard (prepared by sync_engine.js) into the S/O multiple selection
' - For each S/O row, clicks the CV Note hotspot, reads the text line by line, then presses Cancel (never Save)
' - Output (UTF-8, one record per line): SO <TAB> SERIAL <TAB> CHANGED_ON <TAB> CHANGED_AT <TAB> STATUS <TAB> TEXT
'   TEXT lines are joined with the two characters "\n" (backslash is escaped as "\\")
' Env: SAP_SES (session index), CVNOTE_OUT (output file path), CVNOTE_PLANT (default 1840)
Option Explicit
Dim SapGuiAuto, application, connection, session, wshEnv, sesArg, outPath, plant
Set wshEnv = CreateObject("WScript.Shell").Environment("PROCESS")
sesArg = Trim(wshEnv("SAP_SES"))
outPath = Trim(wshEnv("CVNOTE_OUT"))
plant = Trim(wshEnv("CVNOTE_PLANT"))
If plant = "" Then plant = "1840"
If outPath = "" Then
    WScript.Echo "ERROR_NO_OUTPUT: CVNOTE_OUT is not set."
    WScript.Quit 9
End If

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
Set session = Nothing
If sesArg <> "" Then
    Err.Clear
    Set session = application.findById(connection.Id & "/ses[" & sesArg & "]")
Else
    Set session = connection.Children(0)
End If
If Err.Number <> 0 Or session Is Nothing Then
    WScript.Echo "ERROR_NO_SESSION: SAP session ses[" & sesArg & "] not found."
    WScript.Quit 4
End If
' close leftover popups
Dim popRetry
For popRetry = 1 To 3
    Err.Clear
    session.findById("wnd[1]/tbar[0]/btn[12]").press
    If Err.Number <> 0 Then Exit For
Next
On Error GoTo 0

Const P = "wnd[0]/usr/tabsTABSTRIP_MYTAB/tabpBTN01/ssub%_SUBSCREEN_MYTAB:ZPPM6860:1001"
Const NOTE_TEXT_ID = "wnd[1]/usr/cntlCC_CONTAINER_0900/shellcont/shell/shellcont/shell"

session.findById("wnd[0]/tbar[0]/okcd").text = "/nZPPM6860_1"
session.findById("wnd[0]").sendVKey 0

session.findById(P & "/ctxtSO_WERKS-LOW").text = plant
On Error Resume Next
Dim f
For Each f In Array("txtSO_UNAME-LOW", "txtSO_SATNR-LOW", "txtSO_SATNR-HIGH", "ctxtSO_EMONU-LOW", "ctxtSO_EMONU-HIGH", _
                    "ctxtSO_MATNR-LOW", "ctxtSO_MATNR-HIGH", "ctxtSO_EQUNR-LOW", "ctxtSO_EQUNR-HIGH", "txtSO_AUFNR-LOW", _
                    "txtSO_AUFNR-HIGH", "ctxtSO_VERID-LOW", "ctxtSO_VERID-HIGH", "ctxtPA_VARI")
    session.findById(P & "/" & f).text = ""
Next
session.findById(P & "/radRB_ALL").select
' Sales Order(PSO) multiple selection: delete all -> paste clipboard -> confirm
session.findById(P & "/btn%_SO_VBELN_%_APP_%-VALU_PUSH").press
session.findById("wnd[1]/tbar[0]/btn[16]").press
session.findById("wnd[1]/tbar[0]/btn[24]").press
session.findById("wnd[1]/tbar[0]/btn[8]").press
On Error GoTo 0
WScript.StdOut.WriteLine "INPUT_DONE"
session.findById("wnd[0]").sendVKey 8

Dim grid, retry
Set grid = Nothing
For retry = 1 To 240
    On Error Resume Next
    Err.Clear
    Set grid = session.findById("wnd[0]/shellcont/shell")
    If Err.Number = 0 And Not grid Is Nothing Then
        On Error GoTo 0
        Exit For
    End If
    Set grid = Nothing
    On Error GoTo 0
    WScript.Sleep 500
Next
If grid Is Nothing Then
    Dim sb
    sb = ""
    On Error Resume Next
    sb = session.findById("wnd[0]/sbar").Text
    On Error GoTo 0
    If InStr(1, sb, "No data", vbTextCompare) > 0 Or sb <> "" Then
        WScript.Echo "INFO_ZERO_ROWS: " & sb
        WScript.Quit 0
    End If
    WScript.Echo "ERROR_NO_GRID: ZPPM6860_1 list did not load within 120 seconds."
    WScript.Quit 5
End If

' Records are collected in memory and the whole buffer is written to a fresh UTF-8 stream on every save
Dim outBuf
outBuf = ""
Sub SaveOut()
    Dim st
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2
    st.Charset = "utf-8"
    st.Open
    st.WriteText outBuf
    st.SaveToFile outPath, 2
    st.Close
End Sub

Function Esc(s)
    Esc = Replace(Replace(Replace(Replace(s, "\", "\\"), vbTab, " "), vbCr, ""), vbLf, "\n")
End Function

Function ReadNote()
    ' returns text (lines joined by vbLf) or raises status via global
    Dim te, k, txt
    txt = ""
    Set te = session.findById(NOTE_TEXT_ID)
    For k = 0 To te.LineCount - 1
        If k > 0 Then txt = txt & vbLf
        txt = txt & te.GetLineText(k)
    Next
    ' Safety check: compare with the whole text of the control. If line-by-line reading
    ' returned less content (a line was missed), use the whole text instead
    Dim fullTxt, a, b
    fullTxt = ""
    On Error Resume Next
    fullTxt = te.Text
    On Error GoTo 0
    a = Replace(Replace(Replace(fullTxt, vbCr, ""), vbLf, ""), " ", "")
    b = Replace(Replace(txt, vbLf, ""), " ", "")
    If Len(a) > Len(b) Then
        WScript.StdOut.WriteLine "WARN_LINES_SHORT"
        txt = Replace(Replace(fullTxt, vbCrLf, vbLf), vbCr, vbLf)
    End If
    ReadNote = txt
End Function

Sub ClosePopups()
    ' Cancel (F12) only - never Save. A save question (wnd[2]) is answered "No" if it ever appears
    Dim i, w1, w2
    On Error Resume Next
    For i = 1 To 3
        Set w2 = session.findById("wnd[2]", False)
        If Not w2 Is Nothing Then session.findById("wnd[2]/usr/btnSPOP-OPTION2").press
        Set w1 = session.findById("wnd[1]", False)
        If w1 Is Nothing Then Exit For
        session.findById("wnd[1]/tbar[0]/btn[12]").press
    Next
    On Error GoTo 0
End Sub

Dim seen, n, r, so, serial, aedat, aetim, status, text, w, done
Set seen = CreateObject("Scripting.Dictionary")
n = grid.RowCount
done = 0
For r = 0 To n - 1
    so = Trim(grid.GetCellValue(r, "VBELN"))
    If so <> "" And Not seen.Exists(so) Then
        seen.Add so, True
        serial = Trim(grid.GetCellValue(r, "BNAME"))
        aedat = Trim(grid.GetCellValue(r, "AEDAT"))
        aetim = Trim(grid.GetCellValue(r, "AETIM"))
        status = "OK"
        text = ""
        On Error Resume Next
        Err.Clear
        grid.firstVisibleRow = r
        grid.setCurrentCell r, "REMAK"
        grid.clickCurrentCell
        If Err.Number <> 0 Then status = "ERR_CLICK"
        Err.Clear
        Set w = Nothing
        Dim waitI
        For waitI = 1 To 50
            Set w = session.findById("wnd[1]", False)
            If Not w Is Nothing Then Exit For
            WScript.Sleep 60
        Next
        If w Is Nothing Then
            If status = "OK" Then status = "ERR_NO_POPUP"
        Else
            Err.Clear
            text = ReadNote()
            If Err.Number <> 0 Then status = "ERR_READ": text = ""
        End If
        On Error GoTo 0
        ClosePopups
        outBuf = outBuf & so & vbTab & serial & vbTab & aedat & vbTab & aetim & vbTab & status & vbTab & Esc(text) & vbLf
        done = done + 1
        If done Mod 25 = 0 Then
            SaveOut
            WScript.StdOut.WriteLine "PROGRESS:" & done
        End If
    End If
Next

SaveOut
WScript.StdOut.WriteLine "QUERY_DONE:" & done
WScript.Quit 0
