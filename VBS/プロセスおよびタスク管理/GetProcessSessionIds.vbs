' ファイル概要: プロセスごとのセッションIDを取得する。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo GetProcessSessionIds.vbs
' 実行結果: プロセスごとのセッションIDを取得する処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim service
Dim processes
Dim process

' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。

Set service = GetObject("winmgmts:\\.\root\cimv2")
' 処理解説: WMIの Win32_Process を照会し、Name, ProcessId, SessionId を取得します。
Set processes = service.ExecQuery( _
    "SELECT Name, ProcessId, SessionId FROM Win32_Process")

WScript.Echo "Process name" & vbTab & "PID" & vbTab & "Session ID"
For Each process In processes
    WScript.Echo process.Name & vbTab & process.ProcessId & vbTab & _
        process.SessionId
Next
