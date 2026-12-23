' ファイル概要: 現在のユーザー環境変数を一覧表示する。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo ListUserEnvironmentVariables.vbs
' 実行結果: 現在のユーザー環境変数を一覧表示する処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim shell
Dim environment
Dim variable
Set shell = CreateObject("WScript.Shell")
' 処理解説: 現在のユーザースコープの環境変数を列挙します。値を変更しません。
Set environment = shell.Environment("USER")
For Each variable In environment
    WScript.Echo variable
Next
