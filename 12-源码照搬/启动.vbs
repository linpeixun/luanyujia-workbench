' 启动.vbs - start the workbench (public template)
'
' Two things learned the hard way (keep them):
'   1) Keep this file ASCII-only. cscript/wscript read .vbs in the system ANSI code page;
'      a UTF-8 file containing Chinese text dies with "unterminated string constant".
'   2) Some machines cannot start electron.exe from a secondary drive (observed on D:),
'      while the very same binary runs from C:. So prefer a C: copy when one exists.
Option Explicit
Dim fso, sh, root, shellDir, engineData, electron, alt, env
Set fso = CreateObject("Scripting.FileSystemObject")
Set sh = CreateObject("WScript.Shell")
root = fso.GetParentFolderName(WScript.ScriptFullName)
shellDir = root & "\外壳"
engineData = root & "\引擎数据\.dsh"
If Not fso.FolderExists(engineData) Then fso.CreateFolder engineData
Set env = sh.Environment("PROCESS")
env("DSH_PORT") = "3083"
env("DSH_CUSTOMER_HOME") = engineData
env("DSH_SHELL_DIR") = shellDir
alt = sh.ExpandEnvironmentStrings("%LOCALAPPDATA%") & "\LuanyujiaWorkbench\electron\electron.exe"
electron = shellDir & "\node_modules\electron\dist\electron.exe"
If fso.FileExists(alt) Then electron = alt
If fso.FileExists(electron) Then
  sh.CurrentDirectory = shellDir
  sh.Run """" & electron & """ .", 1, False
Else
  MsgBox "Dependencies are not installed yet. Run npm install in:" & vbCrLf & shellDir, 48, "Workbench"
End If