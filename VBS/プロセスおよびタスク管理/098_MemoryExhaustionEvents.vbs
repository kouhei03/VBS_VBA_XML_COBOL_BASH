' ファイル概要: メモリ不足イベントの取得（ダンプなし）。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 098_MemoryExhaustionEvents.vbs
' 実行結果: メモリ不足イベントの取得（ダンプなし）処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim service
Dim events
Dim eventRecord
Dim count

' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。

Set service = GetObject("winmgmts:\\.\root\cimv2")
' 処理解説: WMIの Win32_NTLogEvent を照会し、EventCode,TimeGenerated,RecordNumber を取得します。
Set events = service.ExecQuery("SELECT EventCode,TimeGenerated,RecordNumber FROM Win32_NTLogEvent WHERE Logfile='System' AND EventCode='2004'")
count = 0
For Each eventRecord In events
    WScript.Echo "Event 2004 Time=" & eventRecord.TimeGenerated & " Record=" & eventRecord.RecordNumber
    count = count + 1
    If count >= 20 Then Exit For
Next
If count = 0 Then WScript.Echo "No resource exhaustion event 2004 returned."
