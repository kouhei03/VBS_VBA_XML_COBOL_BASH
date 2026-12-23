' ファイル概要: net accountsでローカルアカウントポリシーを照会する。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 182_PasswordPolicyStatus.vbs
' 実行結果: net accountsでローカルアカウントポリシーを照会する処理の結果やエラーをコンソールに表示します。

Option Explicit

Dim shell
Dim process
Dim output
Dim errorOutput
Dim netPath
Set shell = CreateObject("WScript.Shell")
netPath = shell.ExpandEnvironmentStrings("%SystemRoot%\System32\net.exe")
' 処理解説: 外部プロセスを起動し、出力ストリームと終了コードを取得できるオブジェクトを受け取ります。
Set process = shell.Exec(Chr(34) & netPath & Chr(34) & " accounts")
output = process.StdOut.ReadAll
errorOutput = process.StdErr.ReadAll
If Len(output) > 0 Then WScript.Echo output
If process.ExitCode <> 0 Then
    If Len(errorOutput) > 0 Then WScript.Echo errorOutput
    WScript.Echo "Password policy query failed with exit code " & process.ExitCode
    WScript.Quit process.ExitCode
End If
WScript.Echo "Read-only query; account policy was not changed."
