' ファイル概要: 固定コマンドの同期/非同期呼び出し例。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 146_RunFixedCommand.vbs <sync|async>
'   <>は必須引数、[]は省略可能な引数を示します。値を置き換えて入力してください。
' 実行結果: 固定コマンドの同期/非同期呼び出し例処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。
Dim shell
Dim waitForExit
Dim result
Dim mode
' 処理解説: 必要な引数の数が合わない場合、使い方を表示して終了します。
If WScript.Arguments.Count<>1 Then WScript.Echo "Usage: cscript //nologo 146_RunFixedCommand.vbs <sync|async>": WScript.Quit 2
mode=LCase(WScript.Arguments(0))
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
If mode="sync" Then
    waitForExit=True
ElseIf mode="async" Then
    waitForExit=False
Else
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
    WScript.Echo "Mode must be sync or async."
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 正常終了または検証失敗時の終了コードを設定し、呼び出し元へ処理結果を伝えてスクリプトを停止します。
    WScript.Quit 2
End If
Set shell=CreateObject("WScript.Shell")
result=shell.Run("cmd.exe /c ver",1,waitForExit)
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
If waitForExit Then WScript.Echo "Exit code=" & result Else WScript.Echo "Command launched asynchronously."
