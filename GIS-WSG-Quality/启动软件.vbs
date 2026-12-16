' ============================================================
'  Municipal Rainwater/Sewer Quantity Calculator - Silent Launcher
'  Double-click this file to start. No console window appears.
'  Actual startup logic lives in launcher.py
' ============================================================
Option Explicit

Dim fso, shell, folder, pyw, cmdLine, i, n
Dim candidates

Set fso = CreateObject("Scripting.FileSystemObject")
Set shell = CreateObject("WScript.Shell")

folder = fso.GetParentFolderName(WScript.ScriptFullName)
pyw = ""

candidates = Array( _
    shell.ExpandEnvironmentStrings("%LOCALAPPDATA%\Programs\Python\Python313\pythonw.exe"), _
    shell.ExpandEnvironmentStrings("%LOCALAPPDATA%\Programs\Python\Python312\pythonw.exe"), _
    shell.ExpandEnvironmentStrings("%LOCALAPPDATA%\Programs\Python\Python311\pythonw.exe"), _
    shell.ExpandEnvironmentStrings("%LOCALAPPDATA%\Programs\Python\Python310\pythonw.exe"), _
    shell.ExpandEnvironmentStrings("%ProgramFiles%\Python313\pythonw.exe"), _
    shell.ExpandEnvironmentStrings("%ProgramFiles%\Python312\pythonw.exe"), _
    shell.ExpandEnvironmentStrings("%ProgramFiles%\Python311\pythonw.exe"), _
    shell.ExpandEnvironmentStrings("%ProgramFiles%\Python310\pythonw.exe"))

n = UBound(candidates)

For i = 0 To n
    If fso.FileExists(candidates(i)) Then
        pyw = candidates(i)
        Exit For
    End If
Next

If pyw = "" Then
    MsgBox "Python runtime not found." & vbCrLf & vbCrLf & _
           "Install Python 3.8+ (check Add Python to PATH), then run:" & vbCrLf & _
           "    pip install -r requirements.txt" & vbCrLf & vbCrLf & _
           "Folder: " & folder, vbExclamation, "Launch failed"
    WScript.Quit 1
End If

cmdLine = """" & pyw & """ """ & folder & "\launcher.py"""
shell.Run cmdLine, 0, False
