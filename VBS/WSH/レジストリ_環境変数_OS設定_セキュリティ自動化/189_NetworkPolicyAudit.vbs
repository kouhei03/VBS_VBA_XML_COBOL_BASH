' ファイル概要: Windows TCP/IPの代表的なローカル設定値の存在を確認します。ロールバックはしません。
' 実行方法: cscript //nologo 189_NetworkPolicyAudit.vbs
' 実行結果: TCP/IP関連値の監査（ロールバックなし）。処理結果や状態はコンソールに表示されます。
' 処理解説: レジストリ値を読み取り、値または読み取りエラーを表示します。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim shell
Dim paths
Dim path
Dim value
Set shell = CreateObject("WScript.Shell")
paths = Array( _
    "HKEY_LOCAL_MACHINE\SYSTEM\CurrentControlSet\Services\Tcpip\Parameters\EnableICMPRedirect", _
    "HKEY_LOCAL_MACHINE\SYSTEM\CurrentControlSet\Services\Tcpip\Parameters\DisableIPSourceRouting")
For Each path In paths
    On Error Resume Next
    ' 処理: 対象のレジストリ値を読み取ります。
    value = shell.RegRead(path)
    If Err.Number = 0 Then
        WScript.Echo path & "=" & value
    Else
        WScript.Echo path & "=(default or inaccessible)"
    End If
    Err.Clear
    On Error GoTo 0
Next
WScript.Echo "No registry values were reset."
