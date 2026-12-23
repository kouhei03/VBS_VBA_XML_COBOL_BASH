' ファイル概要: 固定コマンドの実行時間計測。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 153_ProcessTimingDemo.vbs
' 実行結果: 固定コマンドの実行時間計測処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim shell
Dim process
Dim startedAt
Dim elapsed
Dim line
Set shell=CreateObject("WScript.Shell")
startedAt=Timer
' 処理解説: 外部プロセスを起動し、出力ストリームと終了コードを取得できるオブジェクトを受け取ります。
Set process=shell.Exec("cmd.exe /c ver")
Do While Not process.StdOut.AtEndOfStream
    line=process.StdOut.ReadLine
    WScript.Echo line
Loop
Do While Not process.StdErr.AtEndOfStream
    line=process.StdErr.ReadLine
    WScript.Echo "ERROR: " & line
Loop
elapsed=Timer-startedAt
If elapsed<0 Then elapsed=elapsed+86400
WScript.Echo "Elapsed seconds=" & FormatNumber(elapsed,3)
