' ファイル概要: スプーラーサービス状態照会。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 130_PrintSpoolerStatus.vbs
' 実行結果: スプーラーサービス状態照会処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim service
Dim items
Dim item

' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。

Set service = GetObject("winmgmts:\\.\root\cimv2")
' 処理解説: WMIの Win32_Service を照会し、Name,State,ProcessId,StartMode を取得します。
Set items = service.ExecQuery("SELECT Name,State,ProcessId,StartMode FROM Win32_Service WHERE Name='Spooler'")
If items.Count = 0 Then WScript.Echo "Spooler service not found.": WScript.Quit 1
For Each item In items
    WScript.Echo "State=" & item.State & " PID=" & item.ProcessId & " StartMode=" & item.StartMode
Next
