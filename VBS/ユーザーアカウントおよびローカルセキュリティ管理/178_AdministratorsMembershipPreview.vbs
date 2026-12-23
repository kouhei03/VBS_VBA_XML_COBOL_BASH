' ファイル概要: ローカルAdministratorsグループのメンバーを表示する。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 178_AdministratorsMembershipPreview.vbs
' 実行結果: ローカルAdministratorsグループのメンバーを表示する処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim service
Dim groups
Dim group
Dim members
Dim member
Dim domainName
Dim memberName

' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。

Set service = GetObject("winmgmts:\\.\root\cimv2")
' 処理解説: WMIの Win32_Group を照会し、Name, SID を取得します。
Set groups = service.ExecQuery( _
    "SELECT Name, SID FROM Win32_Group WHERE SID='S-1-5-32-544'")
For Each group In groups
    WScript.Echo "Local Administrators group: " & group.Name
    Set members = group.Associators_("Win32_GroupUser")
    For Each member In members
        domainName = ""
        memberName = ""
        If Not IsNull(member.Domain) Then domainName = CStr(member.Domain)
        If Not IsNull(member.Name) Then memberName = CStr(member.Name)
        If Len(domainName) > 0 Then memberName = domainName & "\" & memberName
        WScript.Echo memberName
    Next
Next
WScript.Echo "Membership was inspected only; no user was added."
