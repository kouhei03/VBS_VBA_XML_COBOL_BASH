' ファイル概要: プロセスごとの起動時刻を取得する。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo GetProcessStartTimes.vbs
' 実行結果: プロセスごとの起動時刻を取得する処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim service
Dim processes
Dim process
Dim dateTime
Dim startTime

' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。

Set service = GetObject("winmgmts:\\.\root\cimv2")
' 処理解説: WMIの Win32_Process を照会し、Name, ProcessId, CreationDate を取得します。
Set processes = service.ExecQuery( _
    "SELECT Name, ProcessId, CreationDate FROM Win32_Process")
Set dateTime = CreateObject("WbemScripting.SWbemDateTime")

WScript.Echo "Process name" & vbTab & "PID" & vbTab & "Start time"
For Each process In processes
    If Not IsNull(process.CreationDate) Then
        dateTime.Value = process.CreationDate
        startTime = dateTime.GetVarDate(True)
        WScript.Echo process.Name & vbTab & process.ProcessId & vbTab & _
            CStr(startTime)
    End If
Next
