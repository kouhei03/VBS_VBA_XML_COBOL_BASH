' ファイル概要: プロセス数とワーキングセットの合計を取得する。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo GetProcessSummary.vbs
' 実行結果: プロセス数とワーキングセットの合計を取得する処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim service
Dim processes
Dim process
Dim count
Dim totalWorkingSet

' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。

Set service = GetObject("winmgmts:\\.\root\cimv2")
' 処理解説: WMIの Win32_Process を照会し、ProcessId, WorkingSetSize を取得します。
Set processes = service.ExecQuery( _
    "SELECT ProcessId, WorkingSetSize FROM Win32_Process")

count = 0
totalWorkingSet = 0
For Each process In processes
    count = count + 1
    If Not IsNull(process.WorkingSetSize) Then
        totalWorkingSet = totalWorkingSet + CDbl(process.WorkingSetSize)
    End If
Next

WScript.Echo "Process count: " & count
WScript.Echo "Combined working set (bytes): " & FormatNumber(totalWorkingSet, 0)
