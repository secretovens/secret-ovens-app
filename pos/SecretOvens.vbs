' Secret Ovens POS launcher
' Double-click (via the Desktop icon): starts the app engine hidden if needed, then opens the app window.
' With /server (Windows startup): only starts the engine hidden, no window.
Option Explicit
Dim sh, fso, dir, url, i, onlyServer
Set sh = CreateObject("WScript.Shell")
Set fso = CreateObject("Scripting.FileSystemObject")
dir = fso.GetParentFolderName(WScript.ScriptFullName)
url = "http://localhost:8080"
onlyServer = (WScript.Arguments.Count > 0)

If Not ServerUp() Then
  If Not fso.FolderExists(dir & "\data") Then fso.CreateFolder dir & "\data"
  sh.CurrentDirectory = dir
  sh.Run "cmd /c node server.js >> data\server.log 2>&1", 0, False
  For i = 1 To 40
    WScript.Sleep 500
    If ServerUp() Then Exit For
  Next
  If Not ServerUp() Then
    If Not onlyServer Then MsgBox "Secret Ovens could not start." & vbCrLf & vbCrLf & "Is Node.js installed on this laptop?" & vbCrLf & "Details: " & dir & "\data\server.log", 48, "Secret Ovens"
    WScript.Quit 1
  End If
End If
If onlyServer Then WScript.Quit 0

' Open as an app window (no address bar). Chrome first, then Edge, then the default browser.
On Error Resume Next
Err.Clear
sh.Run "chrome --app=" & url & " --start-maximized", 1, False
If Err.Number <> 0 Then
  Err.Clear
  sh.Run "msedge --app=" & url & " --start-maximized", 1, False
  If Err.Number <> 0 Then
    Err.Clear
    sh.Run url, 1, False
  End If
End If

Function ServerUp()
  Dim x
  ServerUp = False
  On Error Resume Next
  Set x = CreateObject("MSXML2.ServerXMLHTTP.6.0")
  x.setTimeouts 1500, 1500, 1500, 1500
  x.Open "GET", url & "/api/hasdata", False
  x.Send
  If Err.Number = 0 Then
    If x.Status = 200 Then ServerUp = True
  End If
  Err.Clear
  On Error GoTo 0
End Function
