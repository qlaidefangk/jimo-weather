Option Explicit
' Creates a desktop shortcut for the JimoWeather widget.
Dim fso, sh, base, desktop, launcher, link, shortcutName
Set fso = CreateObject("Scripting.FileSystemObject")
Set sh = CreateObject("WScript.Shell")

base = fso.GetParentFolderName(WScript.ScriptFullName)
desktop = sh.SpecialFolders("Desktop")
launcher = base & "\" & ChrW(21551) & ChrW(21160) & ChrW(21363) & ChrW(22696) & ChrW(22825) & ChrW(27668) & ".vbs"

If Not fso.FileExists(launcher) Then
    MsgBox "Launcher not found.", vbCritical, "JimoWeather"
    WScript.Quit 1
End If

shortcutName = ChrW(21363) & ChrW(22696) & ChrW(22825) & ChrW(27668)
Set link = sh.CreateShortcut(desktop & "\" & shortcutName & ".lnk")
link.TargetPath = launcher
link.WorkingDirectory = base
link.Description = ChrW(38738) & ChrW(23707) & ChrW(24066) & ChrW(21363) & ChrW(22696) & ChrW(21306) & ChrW(23454) & ChrW(26102) & ChrW(22825) & ChrW(27668)
link.IconLocation = base & "\app.ico"
link.Save

MsgBox ChrW(26700) & ChrW(38754) & ChrW(24555) & ChrW(25463) & ChrW(26041) & ChrW(24335) & ChrW(24050) & ChrW(21019) & ChrW(24314) & ChrW(12290), vbInformation, ChrW(21363) & ChrW(22696) & ChrW(22825) & ChrW(27668)
