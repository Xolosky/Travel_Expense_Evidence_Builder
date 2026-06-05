' Manual launcher -- run PowerShell window minimized
' This only launches the local app when the user manually double-clicks it.
' It does NOT create persistence, startup tasks, or modify the registry.
Dim objShell
Set objShell = CreateObject("WScript.Shell")

Dim scriptDir
scriptDir = CreateObject("Scripting.FileSystemObject").GetParentFolderName(WScript.ScriptFullName)
Dim ps1Path
ps1Path = scriptDir & "\run_app.ps1"

objShell.Run "powershell.exe -WindowStyle Minimized -ExecutionPolicy Bypass -File """ & ps1Path & """", 0, False
Set objShell = Nothing
