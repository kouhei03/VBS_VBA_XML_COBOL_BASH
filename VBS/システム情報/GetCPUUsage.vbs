' ファイル概要: CPU全体の使用率を取得する。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo GetCPUUsage.vbs
' 実行結果: CPU全体の使用率を取得する処理の結果やエラーをコンソールに表示します。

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
' 処理解説: WMIの Win32_PerfFormattedData_PerfOS_Processor を照会し、Name, PercentProcessorTime を取得します。
Set counters = service.ExecQuery( _
    "SELECT Name, PercentProcessorTime FROM " & _
    "Win32_PerfFormattedData_PerfOS_Processor WHERE Name='_Total'")

For Each counter In counters
    WScript.Echo "Current total CPU usage (%): " & counter.PercentProcessorTime
Next
