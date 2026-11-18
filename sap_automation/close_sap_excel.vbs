' Close SAP export workbooks opened by SAP GUI XXL export (no save prompt). Never kills Excel.
'   cscript close_sap_excel.vbs                      -> close export*/Mappe* workbooks in the active Excel
'   cscript close_sap_excel.vbs "C:\...\export_x.MHTML" ["C:\...\export_y.MHTML" ...]
'                                                    -> close exactly those files, in whichever Excel
'                                                       instance has them open (user workbooks untouched)
' An Excel instance is quit only when it has no remaining (non-PERSONAL) workbooks.
On Error Resume Next
Dim i, arg, wb, xl

Function UserBookCount(app)
    Dim b, n
    n = 0
    For Each b In app.Workbooks
        If InStr(LCase(b.Name), "personal") <> 1 Then n = n + 1
    Next
    UserBookCount = n
End Function

Sub CloseBook(book)
    Dim app
    Err.Clear
    Set app = book.Application
    app.DisplayAlerts = False
    book.Saved = True
    book.Close False
    If UserBookCount(app) = 0 Then app.Quit
End Sub

If WScript.Arguments.Count = 0 Then
    Err.Clear
    Set xl = GetObject(, "Excel.Application")
    If Err.Number = 0 And Not (xl Is Nothing) Then
        Dim toClose, k
        Set toClose = CreateObject("Scripting.Dictionary")
        For Each wb In xl.Workbooks
            If InStr(LCase(wb.Name), "export") = 1 Or InStr(LCase(wb.Name), "mappe") = 1 Then toClose.Add toClose.Count, wb
        Next
        For k = 0 To toClose.Count - 1
            CloseBook toClose(k)
        Next
    End If
Else
    For i = 0 To WScript.Arguments.Count - 1
        arg = Trim(WScript.Arguments(i))
        If arg <> "" Then
            Err.Clear
            Set wb = Nothing
            Set wb = GetObject(arg)
            If Err.Number = 0 And Not (wb Is Nothing) Then CloseBook wb
        End If
    Next
End If

On Error GoTo 0
WScript.Quit 0
