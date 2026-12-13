Set WshShell = CreateObject("WScript.Shell")
exitCode = WshShell.Run("taskkill /f /t /im syncthing.exe", 0, True)
If exitCode = 0 Then
    MsgBox "Syncthing stopped.", 64, "Success"
Else
    MsgBox "Syncthing is not running.", 48, "Notice"
End If