' ファイル概要: 終了コードを定義済みメッセージへ対応づけます（外部コマンドは実行しません）。
' 実行方法: Usage: cscript //nologo 092_ExitCodeMessageMap.vbs <exit-code>
' 実行結果: 終了コードから定義済みメッセージへの対応づけ。処理結果や状態はコンソールに表示されます。
' 処理解説: スクリプト引数を使って対象を特定し、検証後に処理します。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。
Dim code
' 引数の数を検証し、誤った呼び出しではUsageを表示して終了します。
If WScript.Arguments.Count <> 1 Then
    ' 取得した値または処理状態をコンソールへ表示します。
    WScript.Echo "Usage: cscript //nologo 092_ExitCodeMessageMap.vbs <exit-code>"
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 正常終了または検証失敗時の終了コードを設定し、呼び出し元へ処理結果を伝えてスクリプトを停止します。
    WScript.Quit 2
End If
' 処理: 終了コードから定義済みメッセージへの対応づけ。
If Not IsNumeric(WScript.Arguments(0)) Then WScript.Quit 2
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 正常終了または検証失敗時の終了コードを設定し、呼び出し元へ処理結果を伝えてスクリプトを停止します。
If CDbl(WScript.Arguments(0)) < -32768 Or CDbl(WScript.Arguments(0)) > 32767 Then WScript.Quit 2
code = CLng(WScript.Arguments(0))
Select Case code
    Case 0: WScript.Echo "Success: operation completed."
    Case 1: WScript.Echo "General failure: inspect the operation log."
    Case 2: WScript.Echo "Invalid arguments or configuration."
    Case 3: WScript.Echo "Requested item was not found."
    Case Else: WScript.Echo "Unmapped exit code: " & code
End Select
