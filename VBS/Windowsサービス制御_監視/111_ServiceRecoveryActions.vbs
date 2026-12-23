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
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得情報、エラー内容をコンソールへ整形して出力します。文字列連結時は改行やタブを適切に使います。
    WScript.Echo "Usage: cscript //nologo 111_ServiceRecoveryActions.vbs <service-name>"
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 処理不能または検証失敗時の終了コードと、呼び出し元へ伝えるメッセージを設定してスクリプトを停止します。
    WScript.Quit 2
End If
serviceName = Trim(WScript.Arguments(0))
Set validator = New RegExp
' 処理解説: 引数に許可する文字を限定して名前を検証します。
validator.Pattern = "^[A-Za-z0-9_.-]+$"
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 事前条件、ファイルやサービスの存在状態、取得値を判定し、該当時と非該当時の処理を分岐します。
If Not validator.Test(serviceName) Then
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得情報、エラー内容をコンソールへ整形して出力します。文字列連結時は改行やタブを適切に使います。
    WScript.Echo "Use a service name containing only letters, digits, dot, underscore, or hyphen."
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 処理不能または検証失敗時の終了コードと、呼び出し元へ伝えるメッセージを設定してスクリプトを停止します。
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
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得情報、エラー内容をコンソールへ整形して出力します。文字列連結時は改行やタブを適切に使います。
    WScript.Echo line
Loop
' =========================
' 待機・ポーリングブロック
' =========================
' 詳細設定: 状態変化を一定間隔で繰り返し確認します。終了条件、上限、間隔、タイムアウト値を確認して無限ループを防ぎます。
Do While Not process.StdErr.AtEndOfStream
    line = process.StdErr.ReadLine
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得情報、エラー内容をコンソールへ整形して出力します。文字列連結時は改行やタブを適切に使います。
    WScript.Echo "ERROR: " & line
Loop
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 処理不能または検証失敗時の終了コードと、呼び出し元へ伝えるメッセージを設定してスクリプトを停止します。
If process.ExitCode <> 0 Then WScript.Quit process.ExitCode
