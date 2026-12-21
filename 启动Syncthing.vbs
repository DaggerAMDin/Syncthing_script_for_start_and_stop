Set WshShell = CreateObject("WScript.Shell")
Set fso = CreateObject("Scripting.FileSystemObject")

' 获取本脚本所在的文件夹（而不是当前工作目录，双击运行也能正确定位）
scriptDir = fso.GetParentFolderName(WScript.ScriptFullName)

' 拼出同目录下的 syncthing.exe 完整路径
exePath = fso.BuildPath(scriptDir, "syncthing.exe")

' Syncthing 管理页面地址（如果改过端口，只需修改这里）
uiUrl = "http://localhost:8384"

' 先校验文件是否真的存在，不存在就弹窗报错，避免"假启动"
If Not fso.FileExists(exePath) Then
    MsgBox "在当前文件夹里没有找到 syncthing.exe：" & vbCrLf & _
           exePath & vbCrLf & vbCrLf & _
           "请确认脚本和 exe 放在同一个目录，或检查解压后是否还套了一层文件夹。", _
           48, "找不到程序"
    WScript.Quit
End If

' 构建启动命令（exe 路径用双引号包起来，防止路径含空格出错）
' --no-browser：不让 Syncthing 自己弹浏览器，改由本脚本在网页就绪后打开
cmd = """" & exePath & """ --no-console --no-browser"

' 0 = 完全隐藏黑窗口；False = 不等待程序结束（后台运行）
WshShell.Run cmd, 0, False

' 等待管理页面就绪（最多 20 秒），就绪后自动用默认浏览器打开
If WaitForUrl(uiUrl, 20) Then
    WshShell.Run """" & uiUrl & """", 1, False
    MsgBox "Syncthing 已在后台静默启动，并已自动打开管理页面：" & vbCrLf & _
           uiUrl & vbCrLf & vbCrLf & _
           "程序位置：" & exePath, 64, "启动成功"
Else
    MsgBox "Syncthing 已启动，但管理页面暂时没有响应。" & vbCrLf & _
           "请稍后在浏览器中手动访问：" & uiUrl & vbCrLf & vbCrLf & _
           "程序位置：" & exePath, 48, "启动成功（网页未就绪）"
End If

' 轮询检测网页是否可访问：每 0.5 秒一次，最多约 maxSeconds 秒
Function WaitForUrl(url, maxSeconds)
    Dim i, attempts
    attempts = maxSeconds * 2
    For i = 1 To attempts
        If IsUrlReady(url) Then
            WaitForUrl = True
            Exit Function
        End If
        WScript.Sleep 500
    Next
    WaitForUrl = False
End Function

' 检测单个 URL 是否有响应（status > 0 即认为服务已就绪）
Function IsUrlReady(url)
    Dim http, status
    On Error Resume Next
    Set http = CreateObject("MSXML2.XMLHTTP")
    http.Open "GET", url, False
    http.Send
    status = http.status
    IsUrlReady = (status > 0)
    On Error GoTo 0
End Function
