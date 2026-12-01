Option Explicit
Dim SapGuiAuto, application, connection, mode, i, s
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
On Error GoTo 0

mode = "list"
If WScript.Arguments.Count >= 1 Then mode = LCase(Trim(WScript.Arguments(0)))

Function SesNum(sesObj)
    Dim sid, p
    sid = sesObj.Id
    p = InStrRev(sid, "ses[")
    SesNum = Replace(Mid(sid, p + 4), "]", "")
End Function

Function ListSessions()
    Dim txt, x
    txt = ""
    For Each x In connection.Children
        If txt <> "" Then txt = txt & ","
        txt = txt & SesNum(x)
    Next
    ListSessions = txt
End Function

If mode = "open" Then
    Dim wanted, created, beforeCount, waitIdx, baseSes
    wanted = 1
    If WScript.Arguments.Count >= 2 Then wanted = CInt(WScript.Arguments(1))
    Set baseSes = connection.Children(0)
    WScript.Echo "MAIN:" & SesNum(baseSes)
    WScript.Echo "BEFORE:" & ListSessions()
    created = 0
    For i = 1 To wanted
        beforeCount = connection.Children.Count
        If beforeCount >= 6 Then Exit For
        On Error Resume Next
        Err.Clear
        baseSes.createSession
        If Err.Number <> 0 Then
            On Error GoTo 0
            Exit For
        End If
        On Error GoTo 0
        For waitIdx = 1 To 40
            WScript.Sleep 250
            If connection.Children.Count > beforeCount Then Exit For
        Next
        If connection.Children.Count <= beforeCount Then Exit For
        created = created + 1
    Next
    WScript.Sleep 800
    For Each s In connection.Children
        WScript.Echo "SESSION:" & SesNum(s)
    Next
    WScript.Echo "CREATED:" & created
    WScript.Quit 0
ElseIf mode = "close" Then
    For i = 1 To WScript.Arguments.Count - 1
        Dim target, sid
        target = Trim(WScript.Arguments(i))
        sid = connection.Id & "/ses[" & target & "]"
        If sid <> connection.Children(0).Id Then
            On Error Resume Next
            Err.Clear
            connection.CloseSession sid
            If Err.Number <> 0 Then
                Err.Clear
                Set s = application.findById(sid)
                If Err.Number = 0 And Not s Is Nothing Then
                    s.findById("wnd[0]/tbar[0]/okcd").text = "/i"
                    s.findById("wnd[0]").sendVKey 0
                End If
            End If
            On Error GoTo 0
            WScript.Echo "CLOSED:" & target
        End If
    Next
    WScript.Quit 0
Else
    WScript.Echo "SESSIONS:" & ListSessions()
    WScript.Quit 0
End If
