' ファイル概要: ローカルのプロセス件数と代表サービス状態をまとめて表示します。制御操作はしません。
' 実行方法: cscript //nologo 100_ReadOnlyMaintenanceLauncher.vbs
' 実行結果: プロセス数・代表サービス状態の読み取り専用サマリー。処理結果や状態はコンソールに表示されます。
' 処理解説: WMIの照会結果を列挙し、条件に一致する情報を処理します。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim service
Dim processes
Dim process
Dim processCount
Dim name
Dim records
Dim item

' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。

Set service = GetObject("winmgmts:\\.\root\cimv2")
' 処理: WMIの照会結果を処理します。
Set processes = service.ExecQuery("SELECT ProcessId FROM Win32_Process")
processCount = 0
For Each process In processes
    processCount = processCount + 1
Next
WScript.Echo "Local process count=" & processCount
For Each name In Array("Spooler", "W3SVC", "MSSQLSERVER")

    ' =========================
    ' WMI照会ブロック
    ' =========================
    ' 詳細設定: ExecQueryのWQLに指定した項目だけを取得し、不要な情報や変更操作を行わないよう範囲を限定します。

    Set records = service.ExecQuery("SELECT State, StartMode FROM Win32_Service WHERE Name='" & name & "'")
    If records.Count = 0 Then
        WScript.Echo name & "=Not installed"
    Else
        For Each item In records
            WScript.Echo name & "=" & item.State & " StartMode=" & item.StartMode
        Next
    End If
Next
WScript.Echo "Read-only maintenance summary; no process, service, security, or startup changes."
