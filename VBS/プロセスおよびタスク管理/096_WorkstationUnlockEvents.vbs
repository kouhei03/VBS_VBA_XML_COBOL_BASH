' ファイル概要: 画面ロック解除イベント照会。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 096_WorkstationUnlockEvents.vbs
' 実行結果: 画面ロック解除イベント照会処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim service
Dim events
Dim eventRecord
Dim query
Dim count

' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。

Set service = GetObject("winmgmts:\\.\root\cimv2")
' 処理解説: SecurityログのイベントID 4801をロック解除履歴として照会します。
query = "SELECT EventCode,TimeGenerated,RecordNumber,SourceName FROM Win32_NTLogEvent WHERE Logfile='Security' AND EventCode='4801'"

' =========================
' WMI照会ブロック
' =========================
' 詳細設定: ExecQueryのWQLに指定した項目だけを取得し、不要な情報や変更操作を行わないよう範囲を限定します。

Set events = service.ExecQuery(query)
count = 0
For Each eventRecord In events
    WScript.Echo "Event=" & eventRecord.EventCode & " Time=" & eventRecord.TimeGenerated & " Record=" & eventRecord.RecordNumber
    count = count + 1
    If count >= 20 Then Exit For
Next
If count = 0 Then WScript.Echo "No event returned; log permissions/audit policy may limit results."
