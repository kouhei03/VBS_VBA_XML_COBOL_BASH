' ファイル概要: 監査ポリシー状態の読み取り。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 173_ServiceAuditPolicyStatus.vbs
' 実行結果: 監査ポリシー状態の読み取り処理の結果やエラーをコンソールに表示します。

' Windows監査ポリシーを照会します。ポリシーは変更しません。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: この処理で使用するオブジェクト、引数、集計結果、パス等の型をVBScriptの実行前に明示します。

Dim shell
Dim process
Dim line
Set shell = CreateObject("WScript.Shell")
' 処理解説: 外部プロセスを起動し、出力ストリームと終了コードを取得できるオブジェクトを受け取ります。
Set process = shell.Exec("auditpol.exe /get /category:* ")

' =========================
' 待機・ポーリングブロック
' =========================
' 詳細設定: 状態変化を一定間隔で繰り返し確認します。終了条件、上限、間隔、タイムアウト値を確認して無限ループを防ぎます。

Do While Not process.StdOut.AtEndOfStream
    line = process.StdOut.ReadLine
    WScript.Echo line
Loop

' =========================
' 待機・ポーリングブロック
' =========================
' 詳細設定: 状態変化を一定間隔で繰り返し確認します。終了条件、上限、間隔、タイムアウト値を確認して無限ループを防ぎます。

Do While Not process.StdErr.AtEndOfStream
    line = process.StdErr.ReadLine
    WScript.Echo "ERROR: " & line
Loop
If process.ExitCode <> 0 Then WScript.Quit process.ExitCode
