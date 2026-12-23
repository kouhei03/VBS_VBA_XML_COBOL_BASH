' ファイル概要: 単一ホストに最大5回Pingし、コマンド出力を新規ローカルログへ保存します。
' 実行方法: Usage: cscript //nologo 018_PingLatencyReport.vbs <hostname-or-ip> <new-log-file>
' 実行結果: 単一ホストへの限定Ping結果を新規ログへ保存。処理結果や状態はコンソールに表示されます。
' 処理解説: 外部コマンドの標準出力・標準エラーを読み取って結果を処理します。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。
Dim host
Dim re
Dim outputPath
Dim fso
Dim shell
Dim runner
Dim output
Dim line
' 引数の数を検証し、誤った呼び出しではUsageを表示して終了します。
If WScript.Arguments.Count <> 2 Then
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
    WScript.Echo "Usage: cscript //nologo 018_PingLatencyReport.vbs <hostname-or-ip> <new-log-file>"
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 正常終了または検証失敗時の終了コードを設定し、呼び出し元へ処理結果を伝えてスクリプトを停止します。
    WScript.Quit 2
End If
host = WScript.Arguments(0)
Set re = New RegExp
re.Pattern = "^[A-Za-z0-9][A-Za-z0-9.-]{0,252}$"
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 正常終了または検証失敗時の終了コードを設定し、呼び出し元へ処理結果を伝えてスクリプトを停止します。
If Not re.Test(host) Then WScript.Quit 2
' =========================
' ファイルシステムオブジェクト初期化ブロック
' =========================
' 詳細設定: CreateObjectでFileSystemObjectを生成し、パス解決、存在確認、読込、書込、コピー、移動、削除を行います。
Set fso = CreateObject("Scripting.FileSystemObject")
outputPath = fso.GetAbsolutePathName(WScript.Arguments(1))
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 正常終了または検証失敗時の終了コードを設定し、呼び出し元へ処理結果を伝えてスクリプトを停止します。
If fso.FileExists(outputPath) Then WScript.Quit 2
Set shell = CreateObject("WScript.Shell")
' 処理: 外部コマンドの出力を読み取ります。
Set runner = shell.Exec("ping.exe -n 5 -w 1500 " & host)
' =========================
' テキストファイル作成ブロック
' =========================
' 詳細設定: 出力先の上書き可否、文字コード、改行形式を確認してから新規ファイルへ書き込みます。
Set output = fso.CreateTextFile(outputPath, False, True)
' =========================
' 繰り返し・ポーリングブロック
' =========================
' 詳細設定: 終了条件、待機間隔、最大試行回数、タイムアウト値を確認し、状態変化を安全に監視します。
Do While Not runner.StdOut.AtEndOfStream
    line = runner.StdOut.ReadLine
    output.WriteLine line
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
    WScript.Echo line
Loop
output.Close
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 正常終了または検証失敗時の終了コードを設定し、呼び出し元へ処理結果を伝えてスクリプトを停止します。
If runner.ExitCode <> 0 Then WScript.Quit 1
