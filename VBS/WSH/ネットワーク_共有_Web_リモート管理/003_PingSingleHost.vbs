' ファイル概要: 指定した単一ホストへ最大3回だけPingします。ネットワーク範囲の走査はしません。
' 実行方法: Usage: cscript //nologo 003_PingSingleHost.vbs <hostname-or-ip>
' 実行結果: 単一ホストへの上限付きPing。処理結果や状態はコンソールに表示されます。
' 処理解説: 外部コマンドの標準出力・標準エラーを読み取って結果を処理します。
Option Explicit

Dim host
Dim re
Dim shell
Dim runner
Dim line
' 引数の数を検証し、誤った呼び出しではUsageを表示して終了します。
If WScript.Arguments.Count <> 1 Then
    WScript.Echo "Usage: cscript //nologo 003_PingSingleHost.vbs <hostname-or-ip>"
    WScript.Quit 2
End If
host = WScript.Arguments(0)
Set re = New RegExp
re.Pattern = "^[A-Za-z0-9.-]{1,253}$"
If Not re.Test(host) Or Left(host, 1) = "-" Then WScript.Quit 2
Set shell = CreateObject("WScript.Shell")
' 処理: 外部コマンドの出力を読み取ります。
Set runner = shell.Exec("ping.exe -n 3 -w 1500 " & host)
Do While Not runner.StdOut.AtEndOfStream
    line = runner.StdOut.ReadLine
    WScript.Echo line
Loop
If runner.ExitCode <> 0 Then WScript.Quit 1
