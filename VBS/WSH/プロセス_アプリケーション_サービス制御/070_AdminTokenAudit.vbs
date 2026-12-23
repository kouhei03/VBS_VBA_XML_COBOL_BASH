' ファイル概要: PowerShellの固定照会で現在のプロセスが管理者ロールか確認します（昇格はしません）。
' 実行方法: cscript //nologo 070_AdminTokenAudit.vbs
' 実行結果: 管理者ロール照会（昇格なし）。処理結果や状態はコンソールに表示されます。
' 処理解説: 外部コマンドの標準出力・標準エラーを読み取って結果を処理します。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。
Dim shell
Dim runner
Dim line
Set shell = CreateObject("WScript.Shell")
' 処理: 外部コマンドの出力を読み取ります。
Set runner = shell.Exec("powershell.exe -NoProfile -NonInteractive -Command " & Chr(34) & _
    "$p=[Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent(); $p.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)" & Chr(34))
' =========================
' 繰り返し・ポーリングブロック
' =========================
' 詳細設定: 終了条件、待機間隔、最大試行回数、タイムアウト値を確認し、状態変化を安全に監視します。
Do While Not runner.StdOut.AtEndOfStream
    line = Trim(runner.StdOut.ReadLine)
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
    If line <> "" Then WScript.Echo "AdministratorRole=" & line
Loop
' =========================
' 繰り返し・ポーリングブロック
' =========================
' 詳細設定: 終了条件、待機間隔、最大試行回数、タイムアウト値を確認し、状態変化を安全に監視します。
Do While Not runner.StdErr.AtEndOfStream
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
    WScript.Echo "ERROR: " & runner.StdErr.ReadLine
Loop
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 正常終了または検証失敗時の終了コードを設定し、呼び出し元へ処理結果を伝えてスクリプトを停止します。
If runner.ExitCode <> 0 Then WScript.Quit runner.ExitCode
