' ファイル概要: コマンドライン引数表示デモ。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 157_CliArgumentsDemo.vbs [引数 ...]
'   <>は必須引数、[]は省略可能な引数を示します。値を置き換えて入力してください。
' 実行結果: コマンドライン引数表示デモ処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim i
WScript.Echo "Argument count=" & WScript.Arguments.Count
' 処理解説: 引数は0から始まる番号で取得します。
For i=0 To WScript.Arguments.Count-1
    WScript.Echo "Argument " & i & "=" & WScript.Arguments(i)
Next
