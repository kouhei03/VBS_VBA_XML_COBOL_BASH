' ファイル概要: コンソール進捗表示デモ。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 160_ConsoleProgressDemo.vbs
' 実行結果: コンソール進捗表示デモ処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim percent
For percent=0 To 100 Step 10
    WScript.StdOut.Write "Progress: " & percent & "%" & vbCr
    ' 処理解説: 次の処理まで指定されたミリ秒だけ待機します。
    WScript.Sleep 100
Next
WScript.StdOut.WriteLine "Progress: 100%"
