Set fso = CreateObject("Scripting.FileSystemObject")
Set shell = CreateObject("WScript.Shell")
scriptsDir = fso.GetParentFolderName(WScript.ScriptFullName)
daemonScript = fso.BuildPath(scriptsDir, "daemon-runner.mjs")
cmd = "node.exe """ & daemonScript & """"
shell.Run cmd, 0, False
