' ファイル概要: Runキーの登録値を読み取ります。レジストリの変更や自動起動切替は行いません。
' 実行方法: cscript //nologo 099_StartupRegistryAudit.vbs
' 実行結果: Runキー登録値の監査（変更なし）。処理結果や状態はコンソールに表示されます。
' 処理解説: 外部コマンドの標準出力・標準エラーを読み取って結果を処理します。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim shell
Dim runner
Dim line
Set shell = CreateObject("WScript.Shell")
' 処理: 外部コマンドの出力を読み取ります。
Set runner = shell.Exec("powershell.exe -NoProfile -NonInteractive -Command " & Chr(34) & _
    "$paths=@('HKCU:\Software\Microsoft\Windows\CurrentVersion\Run','HKLM:\Software\Microsoft\Windows\CurrentVersion\Run'); foreach($p in $paths){ if(Test-Path $p){ Get-ItemProperty $p | Format-List } }" & Chr(34))
Do While Not runner.StdOut.AtEndOfStream
    WScript.Echo runner.StdOut.ReadLine
Loop
Do While Not runner.StdErr.AtEndOfStream
    WScript.Echo "ERROR: " & runner.StdErr.ReadLine
Loop
If runner.ExitCode <> 0 Then WScript.Quit runner.ExitCode
