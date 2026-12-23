' ファイル概要: 資格情報を含む可能性のある値を伏せてプロキシ設定を確認する。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo InspectProxySettings.vbs
' 実行結果: 資格情報を含む可能性のある値を伏せてプロキシ設定を確認する処理の結果やエラーをコンソールに表示します。

Option Explicit

Dim registry
Dim result
Dim enabled
Dim server
Dim autoConfig
Dim displayValue
Set registry = GetObject("winmgmts:{impersonationLevel=impersonate}!\\.\root\default:StdRegProv")
' 処理解説: 指定した型のレジストリ値をStdRegProvから取得します。
result = registry.GetDWORDValue(&H80000001, "Software\Microsoft\Windows\CurrentVersion\Internet Settings", "ProxyEnable", enabled)
If result = 0 Then WScript.Echo "ProxyEnable=" & enabled
result = registry.GetStringValue(&H80000001, "Software\Microsoft\Windows\CurrentVersion\Internet Settings", "ProxyServer", server)
If result = 0 Then
    displayValue = server
    If InStr(displayValue, "@") > 0 Then displayValue = "(value omitted because it may contain credentials)"
    WScript.Echo "ProxyServer=" & displayValue
End If
result = registry.GetStringValue(&H80000001, "Software\Microsoft\Windows\CurrentVersion\Internet Settings", "AutoConfigURL", autoConfig)
If result = 0 Then WScript.Echo "AutoConfigURL=" & autoConfig
