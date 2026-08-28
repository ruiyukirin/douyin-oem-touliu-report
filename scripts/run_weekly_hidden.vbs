' Silent launcher for OEM weekly report (no console window).
' Usage:  wscript.exe "path\to\this.vbs"
' The matching .ps1 lives next to this .vbs, so no hardcoded path is needed.
Set fso = CreateObject("Scripting.FileSystemObject")
base = fso.GetParentFolderName(WScript.ScriptFullName)
Set sh = CreateObject("WScript.Shell")
cmd = "powershell.exe -NoProfile -NonInteractive -ExecutionPolicy Bypass -File """ & base & "\weekly_report.ps1"""
rc = sh.Run(cmd, 0, True)
WScript.Quit rc
