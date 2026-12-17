' CodeSheet: jalankan pane server tanpa jendela + daftarkan ulang manifest Excel.
' Dipakai oleh shortcut Startup dan oleh run_server.bat /bg.
' Log: addin\server.log
Option Explicit

Dim fso, sh, root, addin, logPath, nodePath, rc, q, cmd, ts, ps1

Set fso = CreateObject("Scripting.FileSystemObject")
Set sh = CreateObject("WScript.Shell")

root = fso.GetParentFolderName(WScript.ScriptFullName)
addin = fso.BuildPath(root, "addin")

If Not fso.FileExists(fso.BuildPath(addin, "server.mjs")) Then WScript.Quit 1

q = Chr(34)

' self-heal: tulis ulang registrasi developer add-in tiap login,
' supaya grup CodeSheet balik sendiri kalau entri registry hilang.
ps1 = fso.BuildPath(root, "_lib\register-addin.ps1")
If fso.FileExists(ps1) Then
  sh.Run "powershell -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File " & q & ps1 & q & " -Quiet", 0, True
End If

' sudah ada yang pegang port 3000? lewati bagian server
rc = sh.Run("powershell -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -Command ""if (Get-NetTCPConnection -State Listen -LocalPort 3000 -ErrorAction SilentlyContinue) { exit 0 } else { exit 1 }""", 0, True)
If rc = 0 Then WScript.Quit 0

nodePath = sh.ExpandEnvironmentStrings("%ProgramFiles%") & "\nodejs\node.exe"
If Not fso.FileExists(nodePath) Then nodePath = "node"

logPath = fso.BuildPath(addin, "server.log")
Set ts = fso.OpenTextFile(logPath, 8, True)
ts.WriteLine "--- " & Now & " start"
ts.Close

cmd = "cmd /c " & q & q & nodePath & q & " server.mjs >> " & q & logPath & q & " 2>&1" & q

sh.CurrentDirectory = addin
sh.Run cmd, 0, False
