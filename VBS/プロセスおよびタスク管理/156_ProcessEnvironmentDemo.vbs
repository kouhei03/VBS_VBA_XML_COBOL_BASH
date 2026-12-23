' ファイル概要: プロセススコープ環境変数のデモ。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 156_ProcessEnvironmentDemo.vbs
' 実行結果: プロセススコープ環境変数のデモ処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。
Dim shell
Dim environment
Set shell=CreateObject("WScript.Shell")
' 処理解説: 環境変数は現在のプロセスのスコープを参照します。
Set environment=shell.Environment("PROCESS")
environment("VBS_PROCESS_DEMO")="temporary-value"
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
WScript.Echo "Process-scope value=" & environment("VBS_PROCESS_DEMO")
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
WScript.Echo "This value is limited to this script process and its children."
