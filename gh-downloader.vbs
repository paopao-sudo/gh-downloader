' GitHub Release 加速下载助手 - 无窗口启动器
' 双击即可启动，不弹出 cmd / PowerShell 控制台窗口
Option Explicit

Dim ws, fso, folder, psExe, cmdLine
Set ws = CreateObject("WScript.Shell")
Set fso = CreateObject("Scripting.FileSystemObject")

folder = fso.GetParentFolderName(WScript.ScriptFullName)
psExe = ws.ExpandEnvironmentStrings("%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe")
If Not fso.FileExists(psExe) Then psExe = "powershell.exe"

cmdLine = """" & psExe & """ -NoProfile -ExecutionPolicy Bypass -STA -WindowStyle Hidden -File """ & folder & "\gh-downloader.ps1"""
ws.Run cmdLine, 0, False
