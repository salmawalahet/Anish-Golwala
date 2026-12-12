Set fso = CreateObject("Scripting.FileSystemObject")
Set shell = CreateObject("WScript.Shell")
appDir = fso.GetParentFolderName(WScript.ScriptFullName)
shell.CurrentDirectory = appDir
' Run Node server silently in background (0 = hidden window, False = do not wait)
shell.Run "cmd /c node server\index.js >> server\server.log 2>&1", 0, False
