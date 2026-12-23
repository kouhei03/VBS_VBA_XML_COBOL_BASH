' ファイル概要: 子プロセスに継承されないプロセススコープ環境変数と作業ディレクトリの例です。
' 実行方法: Usage: cscript //nologo 089_ProcessEnvironmentDemo.vbs <existing-folder>
' 実行結果: プロセス環境変数と作業ディレクトリの例。処理結果や状態はコンソールに表示されます。
' 処理解説: FileSystemObjectで対象パスを確認し、ファイルやフォルダーを処理します。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim fso
Dim shell
Dim env
Dim folder
' 引数の数を検証し、誤った呼び出しではUsageを表示して終了します。
If WScript.Arguments.Count <> 1 Then
    WScript.Echo "Usage: cscript //nologo 089_ProcessEnvironmentDemo.vbs <existing-folder>"
    WScript.Quit 2
End If
' 処理: プロセス環境変数と作業ディレクトリの例。
Set fso = CreateObject("Scripting.FileSystemObject")
folder = fso.GetAbsolutePathName(WScript.Arguments(0))
If Not fso.FolderExists(folder) Then WScript.Quit 2
Set shell = CreateObject("WScript.Shell")
Set env = shell.Environment("PROCESS")
env("VBS_DEMO_VALUE") = "temporary-process-value"
shell.CurrentDirectory = folder
WScript.Echo "VBS_DEMO_VALUE=" & env("VBS_DEMO_VALUE")
WScript.Echo "CurrentDirectory=" & shell.CurrentDirectory
