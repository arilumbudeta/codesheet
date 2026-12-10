' CodeSheet: jalankan pane server tanpa jendela.
' Dipakai oleh shortcut Startup dan oleh run_server.bat /bg.
' Log: addin\server.log
Option Explicit

Dim fso, sh, root, addin, logPath, nodePath, rc, q, cmd, ts

Set fso = CreateObject("Scripting.FileSystemObject")
Set sh = CreateObject("WScript.Shell")

root = fso.GetParentFolderName(WScript.ScriptFullName)
addin = fso.BuildPath(root, "addin")

If Not fso.FileExists(fso.BuildPath(addin, "server.mjs")) Then WScript.Quit 1

' sudah ada yang pegang port 3000? keluar diam-diam
rc = sh.Run("powershell -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -Command ""if (Get-NetTCPConnection -State Listen -LocalPort 3000 -ErrorAction SilentlyContinue) { exit 0 } else { exit 1 }""", 0, True)
If rc = 0 Then WScript.Quit 0

nodePath = sh.ExpandEnvironmentStrings("%ProgramFiles%") & "\nodejs\node.exe"
If Not fso.FileExists(nodePath) Then nodePath = "node"

logPath = fso.BuildPath(addin, "server.log")
Set ts = fso.OpenTextFile(logPath, 8, True)
ts.WriteLine "--- " & Now & " start"
ts.Close

q = Chr(34)
cmd = "cmd /c " & q & q & nodePath & q & " server.mjs >> " & q & logPath & q & " 2>&1" & q

sh.CurrentDirectory = addin
sh.Run cmd, 0, False
