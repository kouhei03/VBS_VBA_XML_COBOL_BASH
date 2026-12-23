' ファイル概要: モニター認識数と情報（配置座標はWMI非対応）。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 091_MonitorCountLayout.vbs
' 実行結果: モニター認識数と情報（配置座標はWMI非対応）処理の結果やエラーをコンソールに表示します。

Option Explicit

Dim service
Dim monitors
Dim monitor
Dim monitorCount
Set service = GetObject("winmgmts:\\.\root\cimv2")
' 処理解説: WMIの Win32_DesktopMonitor を照会し、Name, PNPDeviceID, ScreenWidth, ScreenHeight, Status を取得します。
Set monitors = service.ExecQuery("SELECT Name, PNPDeviceID, ScreenWidth, ScreenHeight, Status FROM Win32_DesktopMonitor")
monitorCount = monitors.Count
WScript.Echo "WMI-reported monitor count: " & monitorCount
For Each monitor In monitors
    WScript.Echo SafeText(monitor.Name) & " " & SafeText(monitor.ScreenWidth) & "x" & SafeText(monitor.ScreenHeight)
    WScript.Echo "PNPDeviceID=" & SafeText(monitor.PNPDeviceID) & " Status=" & SafeText(monitor.Status)
Next
WScript.Echo "Monitor physical arrangement coordinates are not exposed by this query."

Function SafeText(value)
    If IsNull(value) Then
        SafeText = ""
    Else
        SafeText = CStr(value)
    End If
End Function
