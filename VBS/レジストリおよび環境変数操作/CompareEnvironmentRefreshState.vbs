' ファイル概要: レジストリと現在のプロセスのPATHの長さを比較する。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo CompareEnvironmentRefreshState.vbs
' 実行結果: レジストリと現在のプロセスのPATHの長さを比較する処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim shell
Dim registry
Dim processPath
Dim systemPath
Dim userPath
Dim result
Set shell = CreateObject("WScript.Shell")

' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。

Set registry = GetObject("winmgmts:{impersonationLevel=impersonate}!\\.\root\default:StdRegProv")
' 処理解説: 環境変数は現在のプロセスのスコープを参照します。
processPath = shell.Environment("PROCESS")("PATH")
' 処理解説: 指定した型のレジストリ値をStdRegProvから取得します。
result = registry.GetExpandedStringValue(&H80000002, "SYSTEM\CurrentControlSet\Control\Session Manager\Environment", "Path", systemPath)
If result = 0 Then
    WScript.Echo "System registry PATH length=" & Len(systemPath)
Else
    WScript.Echo "System registry PATH unavailable; WMI return code: " & result
End If
result = registry.GetStringValue(&H80000001, "Environment", "Path", userPath)
If result = 0 Then
    WScript.Echo "User registry PATH length=" & Len(userPath)
Else
    WScript.Echo "User registry PATH is not set or unavailable; WMI return code: " & result
End If
WScript.Echo "Current process PATH length=" & Len(processPath)
WScript.Echo "This is a diagnostic comparison only; no environment broadcast was sent."
