' ファイル概要: 対話型セッションを一覧表示する（ログオフなし）。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 189_LogoffSessionPreview.vbs
' 実行結果: 対話型セッションを一覧表示する（ログオフなし）処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim shell
Dim process
Dim output
Dim errorOutput
Dim quserPath
Set shell = CreateObject("WScript.Shell")
quserPath = shell.ExpandEnvironmentStrings("%SystemRoot%\System32\quser.exe")
' 処理解説: 外部プロセスを起動し、出力ストリームと終了コードを取得できるオブジェクトを受け取ります。
Set process = shell.Exec(Chr(34) & quserPath & Chr(34))
output = process.StdOut.ReadAll
errorOutput = process.StdErr.ReadAll
If Len(output) > 0 Then WScript.Echo output
If process.ExitCode <> 0 Then
    If Len(errorOutput) > 0 Then WScript.Echo errorOutput
    WScript.Echo "Session query failed with exit code " & process.ExitCode
    WScript.Quit process.ExitCode
End If
WScript.Echo "Session inventory only; no user was logged off."
