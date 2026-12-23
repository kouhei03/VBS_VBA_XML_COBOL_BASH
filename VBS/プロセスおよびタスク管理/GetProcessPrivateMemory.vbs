' ファイル概要: プロセスごとのプライベートメモリ使用量を取得する。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo GetProcessPrivateMemory.vbs
' 実行結果: プロセスごとのプライベートメモリ使用量を取得する処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim service
Dim processes
Dim process
Dim bytes

' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。

Set service = GetObject("winmgmts:\\.\root\cimv2")
' 処理解説: WMIの Win32_Process を照会し、Name, ProcessId, PrivatePageCount を取得します。
Set processes = service.ExecQuery( _
    "SELECT Name, ProcessId, PrivatePageCount FROM Win32_Process")

WScript.Echo "Process name" & vbTab & "PID" & vbTab & _
    "Private memory (bytes)"
For Each process In processes
    bytes = process.PrivatePageCount
    If IsNull(bytes) Then bytes = "Unavailable"
    WScript.Echo process.Name & vbTab & process.ProcessId & vbTab & bytes
Next
