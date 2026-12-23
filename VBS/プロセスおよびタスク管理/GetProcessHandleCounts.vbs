' ファイル概要: プロセスごとのハンドル数を取得する。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo GetProcessHandleCounts.vbs
' 実行結果: プロセスごとのハンドル数を取得する処理の結果やエラーをコンソールに表示します。

Option Explicit

Dim service
Dim processes
Dim process
Set service = GetObject("winmgmts:\\.\root\cimv2")
' 処理解説: WMIの Win32_Process を照会し、Name, ProcessId, HandleCount を取得します。
Set processes = service.ExecQuery( _
    "SELECT Name, ProcessId, HandleCount FROM Win32_Process")

WScript.Echo "Process name" & vbTab & "PID" & vbTab & "Handles"
For Each process In processes
    WScript.Echo process.Name & vbTab & process.ProcessId & vbTab & _
        process.HandleCount
Next
