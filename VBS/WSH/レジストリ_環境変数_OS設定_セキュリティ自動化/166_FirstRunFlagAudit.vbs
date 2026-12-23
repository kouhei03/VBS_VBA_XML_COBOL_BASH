' ファイル概要: 固定のデモアプリキーに初回起動フラグがあるか照会します。値は削除しません。
' 実行方法: cscript //nologo 166_FirstRunFlagAudit.vbs
' 実行結果: デモ用初回起動フラグの照会。処理結果や状態はコンソールに表示されます。
' 処理解説: レジストリ値を読み取り、値または読み取りエラーを表示します。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim shell
Dim path
Dim value
Set shell = CreateObject("WScript.Shell")
path = "HKEY_CURRENT_USER\Software\WSH\SafeExamples\FirstRunComplete"
On Error Resume Next
' 処理: 対象のレジストリ値を読み取ります。
value = shell.RegRead(path)
If Err.Number <> 0 Then
    WScript.Echo "Demo first-run flag is absent."
Else
    WScript.Echo "Demo first-run flag exists: " & value
End If
On Error GoTo 0
WScript.Echo "No application state was reset."
