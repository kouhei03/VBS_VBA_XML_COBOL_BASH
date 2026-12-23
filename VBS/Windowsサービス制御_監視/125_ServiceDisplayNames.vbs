' ファイル概要: サービス名・表示名の一覧。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 125_ServiceDisplayNames.vbs
' 実行結果: サービス名・表示名の一覧処理の結果やエラーをコンソールに表示します。

' サービス名と表示名を列挙します。表示名の変更はしません。
Option Explicit

Dim service
Dim services
Dim item
Set service = GetObject("winmgmts:\\.\root\cimv2")
' 処理解説: WMIの Win32_Service を照会し、Name, DisplayName, State を取得します。
Set services = service.ExecQuery("SELECT Name, DisplayName, State FROM Win32_Service")
For Each item In services
    WScript.Echo item.Name & vbTab & item.DisplayName & vbTab & item.State
Next
