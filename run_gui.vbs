Set fso = CreateObject("Scripting.FileSystemObject")
Set shell = CreateObject("WScript.Shell")
scriptDir = fso.GetParentFolderName(WScript.ScriptFullName)
target = scriptDir & "\launch_gui.pyw"
pythonw = ""

If shell.ExpandEnvironmentStrings("%USERPROFILE%") <> "%USERPROFILE%" Then
  If fso.FileExists(shell.ExpandEnvironmentStrings("%USERPROFILE%\anaconda3\pythonw.exe")) Then
    pythonw = shell.ExpandEnvironmentStrings("%USERPROFILE%\anaconda3\pythonw.exe")
  End If
End If

If pythonw = "" Then
  If fso.FileExists(shell.ExpandEnvironmentStrings("%LOCALAPPDATA%\Programs\Python\Python313\pythonw.exe")) Then
    pythonw = shell.ExpandEnvironmentStrings("%LOCALAPPDATA%\Programs\Python\Python313\pythonw.exe")
  ElseIf fso.FileExists(shell.ExpandEnvironmentStrings("%LOCALAPPDATA%\Programs\Python\Python312\pythonw.exe")) Then
    pythonw = shell.ExpandEnvironmentStrings("%LOCALAPPDATA%\Programs\Python\Python312\pythonw.exe")
  ElseIf fso.FileExists(shell.ExpandEnvironmentStrings("%LOCALAPPDATA%\Programs\Python\Python311\pythonw.exe")) Then
    pythonw = shell.ExpandEnvironmentStrings("%LOCALAPPDATA%\Programs\Python\Python311\pythonw.exe")
  End If
End If

If pythonw = "" Then
  MsgBox "pythonw.exe를 찾지 못했습니다. README의 터미널 실행 방법을 사용하세요.", vbExclamation, "Vrew 이미지 자동화"
Else
  shell.Run """" & pythonw & """ """ & target & """", 0, False
End If
