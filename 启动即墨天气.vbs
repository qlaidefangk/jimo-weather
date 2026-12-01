Option Explicit
' JimoWeather silent launcher: starts the widget without a console window.
' It also works if this .vbs was copied away from the app folder
' (for example when double-clicked directly inside a zip file).
Dim fso, sh, base, scriptPath, pythonPath, homeDir, candidates, i
Set fso = CreateObject("Scripting.FileSystemObject")
Set sh = CreateObject("WScript.Shell")

base = fso.GetParentFolderName(WScript.ScriptFullName)
scriptPath = base & "\jimo_weather.py"

If Not fso.FileExists(scriptPath) Then
    homeDir = sh.ExpandEnvironmentStrings("%USERPROFILE%")
    candidates = Array( _
        homeDir & "\Desktop\JimoWeather\jimo_weather.py", _
        sh.ExpandEnvironmentStrings("%LOCALAPPDATA%") & "\JimoWeather\jimo_weather.py" _
    )
    For i = 0 To UBound(candidates)
        If fso.FileExists(candidates(i)) Then
            scriptPath = candidates(i)
            base = fso.GetParentFolderName(scriptPath)
            Exit For
        End If
    Next
End If

If Not fso.FileExists(scriptPath) Then
    MsgBox "jimo_weather.py was not found." & vbCrLf & vbCrLf & _
           "Please keep this launcher in the JimoWeather folder, or run the" & vbCrLf & _
           "desktop shortcut instead." & vbCrLf & vbCrLf & _
           "Looked next to: " & base, vbCritical, "JimoWeather"
    WScript.Quit 1
End If

sh.CurrentDirectory = base

' 1) Optional portable runtime shipped with the widget.
pythonPath = base & "\runtime\pythonw.exe"
If fso.FileExists(pythonPath) Then
    sh.Run Chr(34) & pythonPath & Chr(34) & " " & Chr(34) & scriptPath & Chr(34), 0, False
    WScript.Quit 0
End If

' 2) Optional local Python runtime.
pythonPath = sh.ExpandEnvironmentStrings("%LOCALAPPDATA%") & "\Programs\Python\Python312\pythonw.exe"
If fso.FileExists(pythonPath) Then
    sh.Run Chr(34) & pythonPath & Chr(34) & " " & Chr(34) & scriptPath & Chr(34), 0, False
    WScript.Quit 0
End If

' 3) A normal Python installation on PATH.
On Error Resume Next
sh.Run "pyw.exe " & Chr(34) & scriptPath & Chr(34), 0, False
If Err.Number = 0 Then
    WScript.Quit 0
End If
Err.Clear
sh.Run "pythonw.exe " & Chr(34) & scriptPath & Chr(34), 0, False
If Err.Number = 0 Then
    WScript.Quit 0
End If
Err.Clear
sh.Run "python.exe " & Chr(34) & scriptPath & Chr(34), 0, False
If Err.Number = 0 Then
    WScript.Quit 0
End If
On Error GoTo 0

MsgBox "Python 3 was not found. Please install Python 3.10+ and try again.", vbCritical, "JimoWeather"
WScript.Quit 1
