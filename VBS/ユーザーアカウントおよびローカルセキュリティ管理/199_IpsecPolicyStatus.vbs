' ファイル概要: 接続セキュリティルールを照会する（IPsecポリシー変更なし）。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 199_IpsecPolicyStatus.vbs
' 実行結果: 接続セキュリティルールを照会する（IPsecポリシー変更なし）処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim shell
Dim process
Dim line
Dim ruleCount
Dim netshPath
Set shell = CreateObject("WScript.Shell")
netshPath = shell.ExpandEnvironmentStrings("%SystemRoot%\System32\netsh.exe")
' 処理解説: 外部プロセスを起動し、出力ストリームと終了コードを取得できるオブジェクトを受け取ります。
Set process = shell.Exec(Chr(34) & netshPath & Chr(34) & _
    " advfirewall consec show rule name=all")
ruleCount = 0
Do While Not process.StdOut.AtEndOfStream
    line = process.StdOut.ReadLine
    If InStr(1, line, "Rule Name", vbTextCompare) > 0 Then ruleCount = ruleCount + 1
Loop
Do While Not process.StdErr.AtEndOfStream
    WScript.Echo "ERROR: " & process.StdErr.ReadLine
Loop
If process.ExitCode <> 0 Then
    WScript.Echo "IPsec/connections rule query failed with exit code " & process.ExitCode
    WScript.Quit process.ExitCode
End If
WScript.Echo "Connection security rule labels found: " & ruleCount
WScript.Echo "Read-only query; IPsec policy was not changed."
