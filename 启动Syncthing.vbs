Set WshShell = CreateObject("WScript.Shell")
Set fso = CreateObject("Scripting.FileSystemObject")

' 获取本脚本所在的文件夹（而不是当前工作目录，双击运行也能正确定位）
scriptDir = fso.GetParentFolderName(WScript.ScriptFullName)

' 拼出同目录下的 syncthing.exe 完整路径
exePath = fso.BuildPath(scriptDir, "syncthing.exe")

' 先校验文件是否真的存在，不存在就弹窗报错，避免“假启动”
If Not fso.FileExists(exePath) Then
    MsgBox "在当前文件夹里没有找到 syncthing.exe：" & vbCrLf & _
           exePath & vbCrLf & vbCrLf & _
           "请确认脚本和 exe 放在同一个目录，或检查解压后是否还套了一层文件夹。", _
           48, "找不到程序"
    WScript.Quit
End If

' 构建启动命令（exe 路径用双引号包起来，防止路径含空格出错）
cmd = """" & exePath & """ --no-console --no-browser"

' 0 = 完全隐藏黑窗口；False = 不等待程序结束（后台运行）
WshShell.Run cmd, 0, False

MsgBox "Syncthing 已在后台静默启动！" & vbCrLf & _
       "程序位置：" & exePath & vbCrLf & vbCrLf & _
       "你可以随时通过浏览器访问 http://localhost:8384 进行管理。", 64, "启动成功"