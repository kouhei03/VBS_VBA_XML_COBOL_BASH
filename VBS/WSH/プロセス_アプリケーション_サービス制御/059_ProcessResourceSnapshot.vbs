' ファイル概要: プロセスごとのCPUカウンターとprivate working setを一時点で表示します。
' 実行方法: cscript //nologo 059_ProcessResourceSnapshot.vbs
' 実行結果: CPUカウンターとprivate working setのスナップショット。処理結果や状態はコンソールに表示されます。
' 処理解説: WMIの照会結果を列挙し、条件に一致する情報を処理します。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim service
Dim records
Dim item

' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。

Set service = GetObject("winmgmts:\\.\root\cimv2")
' 処理: WMIの照会結果を処理します。
Set records = service.ExecQuery("SELECT Name, IDProcess, PercentProcessorTime, WorkingSetPrivate FROM Win32_PerfFormattedData_PerfProc_Process")
WScript.Echo "Name" & vbTab & "PID" & vbTab & "CPU%" & vbTab & "PrivateWorkingSetBytes"
For Each item In records
    If item.IDProcess > 0 Then WScript.Echo item.Name & vbTab & item.IDProcess & vbTab & item.PercentProcessorTime & vbTab & item.WorkingSetPrivate
Next
