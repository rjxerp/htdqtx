' 合同提醒程序静默启动脚本
' 此脚本会隐藏命令行窗口运行Python程序
' 使用方法：双击此文件即可运行

Set ws = CreateObject("WScript.Shell")
' 获取当前脚本所在目录
current_dir = ws.CurrentDirectory
' 使用绝对路径运行Python程序，0表示隐藏窗口
ws.Run "cmd /c cd /d """ & current_dir & """ && python HeTong_tixingv1.6.py", 0, False