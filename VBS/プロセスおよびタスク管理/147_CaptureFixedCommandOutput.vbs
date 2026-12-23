' ファイル概要: 固定コマンドの出力/エラー取得例。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 147_CaptureFixedCommandOutput.vbs
' 実行結果: 固定コマンドの出力/エラー取得例処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim shell
Dim process
Dim outputText
Dim errorText
Set shell=CreateObject("WScript.Shell")
' 処理解説: 外部プロセスを起動し、出力ストリームと終了コードを取得できるオブジェクトを受け取ります。
Set process=shell.Exec("cmd.exe /c ver")
outputText=""
errorText=""
Do While Not process.StdOut.AtEndOfStream
    outputText=outputText & process.StdOut.ReadLine & vbCrLf
Loop
Do While Not process.StdErr.AtEndOfStream
    errorText=errorText & process.StdErr.ReadLine & vbCrLf
Loop
WScript.Echo "STDOUT:" & vbCrLf & outputText
WScript.Echo "STDERR:" & vbCrLf & errorText
WScript.Echo "ExitCode=" & process.ExitCode
