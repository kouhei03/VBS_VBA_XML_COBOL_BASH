' ファイル概要: プロセスごとのCPU使用率を取得する。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo GetProcessCPUUsage.vbs
' 実行結果: プロセスごとのCPU使用率を取得する処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim service
Dim counters
Dim counter

' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。

Set service = GetObject("winmgmts:\\.\root\cimv2")
' 処理解説: WMIの Win32_PerfFormattedData_PerfProc_Process を照会し、Name, IDProcess, PercentProcessorTime を取得します。
Set counters = service.ExecQuery( _
    "SELECT Name, IDProcess, PercentProcessorTime " & _
    "FROM Win32_PerfFormattedData_PerfProc_Process WHERE IDProcess > 0")

WScript.Echo "Process name" & vbTab & "PID" & vbTab & _
    "CPU counter (%)"
For Each counter In counters
    WScript.Echo counter.Name & vbTab & counter.IDProcess & vbTab & _
        counter.PercentProcessorTime
Next
