' ファイル概要: イベントログの容量と上書き設定を一覧表示する。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 147_EventLogPolicyStatus.vbs
' 実行結果: イベントログの容量と上書き設定を一覧表示する処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim service
Dim logs
Dim logItem

' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。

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
