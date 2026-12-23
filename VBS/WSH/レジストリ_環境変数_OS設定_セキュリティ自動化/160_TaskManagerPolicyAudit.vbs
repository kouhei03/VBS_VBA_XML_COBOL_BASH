' ファイル概要: 現在のユーザーのTask Manager制限ポリシーを照会します。
' 実行方法: cscript //nologo 160_TaskManagerPolicyAudit.vbs
' 実行結果: Task Manager制限ポリシー確認。処理結果や状態はコンソールに表示されます。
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
path = "HKEY_CURRENT_USER\Software\Microsoft\Windows\CurrentVersion\Policies\System\DisableTaskMgr"
On Error Resume Next
' 処理: 対象のレジストリ値を読み取ります。
value = shell.RegRead(path)
If Err.Number <> 0 Then
    WScript.Echo "DisableTaskMgr=(not set)"
Else
    WScript.Echo "DisableTaskMgr=" & value & " (1=disabled, 0=enabled)"
End If
On Error GoTo 0
WScript.Echo "Registry was not modified."
