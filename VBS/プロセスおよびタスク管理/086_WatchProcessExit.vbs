' ファイル概要: プロセス終了の期限付き監視（再起動なし）。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 086_WatchProcessExit.vbs <process.exe> <timeout-seconds-1-300>
'   <>は必須引数、[]は省略可能な引数を示します。値を置き換えて入力してください。
' 実行結果: プロセス終了の期限付き監視（再起動なし）処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。
Dim service
Dim records
Dim processName
Dim validator
Dim timeoutSeconds
Dim wasRunning
Dim elapsed
' 処理解説: 必要な引数の数が合わない場合、使い方を表示して終了します。
If WScript.Arguments.Count <> 2 Then WScript.Echo "Usage: cscript //nologo 086_WatchProcessExit.vbs <process.exe> <timeout-seconds-1-300>": WScript.Quit 2
processName = WScript.Arguments(0)
Set validator = New RegExp
' 処理解説: 引数に許可する文字を限定して名前を検証します。
validator.Pattern = "^[A-Za-z0-9_.-]+$"
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 正常終了または検証失敗時の終了コードを設定し、呼び出し元へ処理結果を伝えてスクリプトを停止します。
If Not validator.Test(processName) Or Not IsNumeric(WScript.Arguments(1)) Then WScript.Echo "Invalid arguments.": WScript.Quit 2
timeoutSeconds = CLng(WScript.Arguments(1))
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 正常終了または検証失敗時の終了コードを設定し、呼び出し元へ処理結果を伝えてスクリプトを停止します。
If timeoutSeconds < 1 Or timeoutSeconds > 300 Then WScript.Echo "Timeout must be 1..300 seconds.": WScript.Quit 2
' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。
Set service = GetObject("winmgmts:\\.\root\cimv2")
' 処理解説: WMIの Win32_Process を照会し、ProcessId を取得します。
Set records = service.ExecQuery("SELECT ProcessId FROM Win32_Process WHERE Name = '" & processName & "'")
wasRunning = (records.Count > 0)
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 正常終了または検証失敗時の終了コードを設定し、呼び出し元へ処理結果を伝えてスクリプトを停止します。
If Not wasRunning Then WScript.Echo "Process is not running: " & processName: WScript.Quit 1
For elapsed = 1 To timeoutSeconds
    ' 処理解説: 次の処理まで指定されたミリ秒だけ待機します。
    WScript.Sleep 1000
' =========================
' WMI照会ブロック
' =========================
' 詳細設定: ExecQueryのWQLに指定した項目だけを取得し、不要な情報や変更操作を行わないよう範囲を限定します。
    Set records = service.ExecQuery("SELECT ProcessId FROM Win32_Process WHERE Name = '" & processName & "'")
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 正常終了または検証失敗時の終了コードを設定し、呼び出し元へ処理結果を伝えてスクリプトを停止します。
    If records.Count = 0 Then WScript.Echo "Process exit observed after " & elapsed & " seconds.": WScript.Quit 0
Next
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
WScript.Echo "Process remained present for the observation window."
