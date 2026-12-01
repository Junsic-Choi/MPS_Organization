' Start the MPS dashboard server watchdog without a console window.
' Used by the launcher .bat files and the optional Windows startup entry.
Set fso = CreateObject("Scripting.FileSystemObject")
Set shell = CreateObject("WScript.Shell")
dir = fso.GetParentFolderName(WScript.ScriptFullName)
shell.CurrentDirectory = dir
' A previous admin "shutdown" leaves sap_cache\server.stop; clear it so a new start works
stopFlag = dir & "\sap_cache\server.stop"
If fso.FileExists(stopFlag) Then fso.DeleteFile stopFlag, True
shell.Run "cmd /c """ & dir & "\server_watchdog.bat""", 0, False
