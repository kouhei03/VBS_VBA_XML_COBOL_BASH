' ファイル概要: イベントログの容量と上書き設定を一覧表示する。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 147_EventLogPolicyStatus.vbs
' 実行結果: イベントログの容量と上書き設定を一覧表示する処理の結果やエラーをコンソールに表示します。

Option Explicit

Dim service
Dim logs
Dim logItem
Set service = GetObject("winmgmts:\\.\root\cimv2")
' 処理解説: WMIの Win32_NTEventLogFile を照会し、Name, FileName, FileSize, MaxFileSize, OverwritePolicy, OverwriteOutdated を取得します。
Set logs = service.ExecQuery( _
    "SELECT Name, FileName, FileSize, MaxFileSize, OverwritePolicy, OverwriteOutdated " & _
    "FROM Win32_NTEventLogFile")
WScript.Echo "Log" & vbTab & "CurrentBytes" & vbTab & "MaximumBytes" & vbTab & "OverwritePolicy"
For Each logItem In logs
    WScript.Echo logItem.Name & vbTab & logItem.FileSize & vbTab & _
        logItem.MaxFileSize & vbTab & logItem.OverwritePolicy
Next
WScript.Echo "Read-only query; log settings were not changed."
