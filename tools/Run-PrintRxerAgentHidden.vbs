Option Explicit

Dim shell
Dim fso
Dim scriptDirectory
Dim repoRoot
Dim exePath
Dim configPath
Dim command
Dim escapedExePath
Dim query
Dim processes

Set shell = CreateObject("WScript.Shell")
Set fso = CreateObject("Scripting.FileSystemObject")

scriptDirectory = fso.GetParentFolderName(WScript.ScriptFullName)
repoRoot = fso.GetParentFolderName(scriptDirectory)
exePath = fso.BuildPath(repoRoot, "bin\PrintRxer.Agent.exe")
configPath = fso.BuildPath(repoRoot, "config\printrxer.settings.json")

escapedExePath = Replace(exePath, "\", "\\")
query = "SELECT ProcessId FROM Win32_Process WHERE Name = 'PrintRxer.Agent.exe' AND ExecutablePath = '" & escapedExePath & "'"
Set processes = GetObject("winmgmts:\\.\root\cimv2").ExecQuery(query)
If processes.Count > 0 Then
    WScript.Quit 0
End If

command = """" & exePath & """ watch --config """ & configPath & """"

shell.Run command, 0, False
