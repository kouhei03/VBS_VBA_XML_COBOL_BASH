' ファイル概要: 指定した単一ホスト名をDNS解決します。逆引きは単一IPアドレスのみ対象です。
' 実行方法: Usage: cscript //nologo 010_DnsLookup.vbs <hostname-or-ip>
' 実行結果: 単一ホストのDNS名前解決。処理結果や状態はコンソールに表示されます。
' 処理解説: 外部コマンドの標準出力・標準エラーを読み取って結果を処理します。
Option Explicit

Dim host
Dim re
Dim shell
Dim runner
Dim line
' 引数の数を検証し、誤った呼び出しではUsageを表示して終了します。
If WScript.Arguments.Count <> 1 Then
    WScript.Echo "Usage: cscript //nologo 010_DnsLookup.vbs <hostname-or-ip>"
    WScript.Quit 2
End If
host = WScript.Arguments(0)
Set re = New RegExp
re.Pattern = "^[A-Za-z0-9.-]{1,253}$"
If Not re.Test(host) Or Left(host, 1) = "-" Then WScript.Quit 2
Set shell = CreateObject("WScript.Shell")
' 処理: 外部コマンドの出力を読み取ります。
Set runner = shell.Exec("nslookup.exe " & host)
Do While Not runner.StdOut.AtEndOfStream
    line = runner.StdOut.ReadLine
    WScript.Echo line
Loop
If runner.ExitCode <> 0 Then WScript.Quit 1
