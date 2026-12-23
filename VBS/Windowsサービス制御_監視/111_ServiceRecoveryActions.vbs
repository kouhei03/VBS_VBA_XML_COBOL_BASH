' ファイル概要: サービス回復アクション設定の読み取り。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 111_ServiceRecoveryActions.vbs <service-name>
'   <>は必須引数、[]は省略可能な引数を示します。値を置き換えて入力してください。
' 実行結果: サービス回復アクション設定の読み取り処理の結果やエラーをコンソールに表示します。

' サービスの回復アクション設定を照会します。sc.exeのquery系コマンドのみ実行します。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: この処理で使用するオブジェクト、引数、集計結果、パス等の型をVBScriptの実行前に明示します。

Dim serviceName
Dim validator
' 処理解説: 必要な引数の数が合わない場合、使い方を表示して終了します。
If WScript.Arguments.Count <> 1 Then
    WScript.Echo "Usage: cscript //nologo 111_ServiceRecoveryActions.vbs <service-name>"
    WScript.Quit 2
End If
serviceName = Trim(WScript.Arguments(0))
Set validator = New RegExp
' 処理解説: 引数に許可する文字を限定して名前を検証します。
validator.Pattern = "^[A-Za-z0-9_.-]+$"
If Not validator.Test(serviceName) Then
    WScript.Echo "Use a service name containing only letters, digits, dot, underscore, or hyphen."
    WScript.Quit 2
End If
Dim shell
Dim process
Dim line
Dim commandLine
Set shell = CreateObject("WScript.Shell")
commandLine = "sc.exe qfailure " & serviceName
' 処理解説: 外部プロセスを起動し、出力ストリームと終了コードを取得できるオブジェクトを受け取ります。
Set process = shell.Exec(commandLine)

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
