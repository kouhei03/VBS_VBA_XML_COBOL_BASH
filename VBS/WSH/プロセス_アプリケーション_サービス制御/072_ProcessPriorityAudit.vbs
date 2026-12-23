' ファイル概要: プロセス優先度を照会します。優先度・CPU affinityの変更は行いません。
' 実行方法: cscript //nologo 072_ProcessPriorityAudit.vbs
' 実行結果: プロセス優先度の照会（変更なし）。処理結果や状態はコンソールに表示されます。
' 処理解説: WMIの照会結果を列挙し、条件に一致する情報を処理します。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim service
Dim records
Dim process

' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。

Set service = GetObject("winmgmts:\\.\root\cimv2")
' 処理: WMIの照会結果を処理します。
Set records = service.ExecQuery("SELECT Name, ProcessId, Priority FROM Win32_Process")
For Each process In records
    WScript.Echo process.Name & vbTab & process.ProcessId & vbTab & "Priority=" & process.Priority
Next
WScript.Echo "Read-only audit; no scheduling settings changed."
