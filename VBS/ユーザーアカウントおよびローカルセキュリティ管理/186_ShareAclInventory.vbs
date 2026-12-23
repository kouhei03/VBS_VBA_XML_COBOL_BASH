' ファイル概要: 共有フォルダーのDACLとアクセスマスクを取得する。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 186_ShareAclInventory.vbs
' 実行結果: 共有フォルダーのDACLとアクセスマスクを取得する処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim service
Dim settings
Dim setting
Dim descriptor
Dim result
Dim entry
Dim trustee
Dim domainName
Dim trusteeName

' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。

Set service = GetObject("winmgmts:\\.\root\cimv2")
' 処理解説: WMIの Win32_LogicalShareSecuritySetting を照会し、Name を取得します。
Set settings = service.ExecQuery( _
    "SELECT Name FROM Win32_LogicalShareSecuritySetting")
For Each setting In settings
    result = setting.GetSecurityDescriptor(descriptor)
    If result = 0 Then
        WScript.Echo "Share: " & setting.Name
        If IsArray(descriptor.DACL) Then
            For Each entry In descriptor.DACL
                Set trustee = entry.Trustee
                domainName = ""
                trusteeName = ""
                If Not IsNull(trustee.Domain) Then domainName = CStr(trustee.Domain)
                If Not IsNull(trustee.Name) Then trusteeName = CStr(trustee.Name)
                If Len(domainName) > 0 Then trusteeName = domainName & "\" & trusteeName
                WScript.Echo "  " & trusteeName & " ACE=" & entry.AceType & _
                    " mask=" & entry.AccessMask
            Next
        End If
    Else
        WScript.Echo "Share ACL unavailable: " & setting.Name & _
            " (return code " & result & ")"
    End If
Next
WScript.Echo "ACLs were inspected only; no permissions were changed."
