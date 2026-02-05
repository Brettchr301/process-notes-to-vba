Set objShell = CreateObject("WScript.Shell")
strPath = Replace(WScript.ScriptFullName, WScript.ScriptName, "")
objShell.CurrentDirectory = strPath
objShell.Run "powershell.exe -ExecutionPolicy Bypass -WindowStyle Hidden -File """ & strPath & "UI.ps1""", 0, False
Set objShell = Nothing
