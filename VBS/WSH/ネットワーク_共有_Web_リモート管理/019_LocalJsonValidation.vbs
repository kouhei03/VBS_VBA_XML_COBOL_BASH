' ファイル概要: ローカルのJSONファイルをPowerShell ConvertFrom-Jsonで構文検証します。
' 実行方法: Usage: cscript //nologo 019_LocalJsonValidation.vbs <local-json-file>
' 実行結果: ローカルJSONファイルの構文検証。処理結果や状態はコンソールに表示されます。
' 処理解説: 外部コマンドの標準出力・標準エラーを読み取って結果を処理します。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim fso
Dim path
Dim shell
Dim command
Dim runner
Dim line
' 引数の数を検証し、誤った呼び出しではUsageを表示して終了します。
If WScript.Arguments.Count <> 1 Then
    WScript.Echo "Usage: cscript //nologo 019_LocalJsonValidation.vbs <local-json-file>"
    WScript.Quit 2
End If

' =========================
' ファイルシステムオブジェクト初期化ブロック
' =========================
' 詳細設定: CreateObjectでFileSystemObjectを生成し、パス解決、存在確認、読込、書込、コピー、移動、削除を行います。

Set fso = CreateObject("Scripting.FileSystemObject")
path = fso.GetAbsolutePathName(WScript.Arguments(0))
If Not fso.FileExists(path) Then WScript.Quit 2
Set shell = CreateObject("WScript.Shell")
command = "$null = Get-Content -Raw -LiteralPath '" & Replace(path, "'", "''") & "' | ConvertFrom-Json"
' 処理: 外部コマンドの出力を読み取ります。
Set runner = shell.Exec("powershell.exe -NoProfile -NonInteractive -Command " & Chr(34) & command & Chr(34))
Do While Not runner.StdOut.AtEndOfStream
    line = runner.StdOut.ReadLine
    If line <> "" Then WScript.Echo line
Loop
Do While Not runner.StdErr.AtEndOfStream
    WScript.Echo "ERROR: " & runner.StdErr.ReadLine
Loop
If runner.ExitCode <> 0 Then
    WScript.Echo "Invalid JSON or PowerShell JSON parser failure."
    WScript.Quit runner.ExitCode
End If
WScript.Echo "JSON syntax parsed successfully."
