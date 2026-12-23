' ファイル概要: 作成予定のグループ名を検証する（作成なし）。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 180_CreateLocalGroupPreview.vbs <group-name>
'   <>は必須引数、[]は省略可能な引数を示します。値を置き換えて入力してください。
' 実行結果: 作成予定のグループ名を検証する（作成なし）処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim groupName
Dim expression
' 処理解説: 必要な引数の数が合わない場合、使い方を表示して終了します。
If WScript.Arguments.Count <> 1 Then
    WScript.Echo "Usage: cscript //nologo 180_CreateLocalGroupPreview.vbs <group-name>"
    WScript.Quit 2
End If
groupName = WScript.Arguments(0)
Set expression = New RegExp
expression.Pattern = "^[A-Za-z0-9][A-Za-z0-9._-]{0,47}$"
If Not expression.Test(groupName) Then
    WScript.Echo "Group name must be 1-48 safe ASCII characters."
    WScript.Quit 2
End If
WScript.Echo "READ-ONLY PREVIEW; no local group was created."
WScript.Echo "Proposed group name: " & groupName
