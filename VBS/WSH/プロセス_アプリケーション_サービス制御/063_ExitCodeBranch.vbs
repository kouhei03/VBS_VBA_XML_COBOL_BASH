' ファイル概要: 固定コマンドの終了コードを取得し、成功／失敗の分岐例を表示します。
' 実行方法: cscript //nologo 063_ExitCodeBranch.vbs
' 実行結果: 固定コマンドの終了コード分岐。処理結果や状態はコンソールに表示されます。
' 処理解説: WScript.Shellでコマンドを実行し、終了コードに応じて結果を処理します。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim shell
Dim exitCode
Set shell = CreateObject("WScript.Shell")
' 処理: 外部コマンドを実行し、終了コードを取得します。
exitCode = shell.Run("cmd.exe /c ver", 1, True)
If exitCode = 0 Then
    WScript.Echo "Success: Windows version query completed."
Else
    WScript.Echo "Failure: fixed command returned " & exitCode
    WScript.Quit exitCode
End If
