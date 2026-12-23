' ファイル概要: グループのメンバーを確認する（削除なし）。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 179_GroupMemberRemovalPreview.vbs <local-group> <member>
'   <>は必須引数、[]は省略可能な引数を示します。値を置き換えて入力してください。
' 実行結果: グループのメンバーを確認する（削除なし）処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim groupName
Dim userName
Dim service
Dim groups
Dim group
Dim members
Dim member
Dim groupFound
Dim memberFound
Dim memberDomain
Dim memberName
Dim separator
Dim memberLabel
' 処理解説: 必要な引数の数が合わない場合、使い方を表示して終了します。
If WScript.Arguments.Count <> 2 Then
    WScript.Echo "Usage: cscript //nologo 179_GroupMemberRemovalPreview.vbs <local-group> <member>"
    WScript.Quit 2
End If
groupName = WScript.Arguments(0)
userName = WScript.Arguments(1)
If Not IsSafeName(groupName) Or Not IsSafeName(userName) Then
    WScript.Echo "Names may contain only letters, digits, dot, underscore, hyphen, and backslash."
    WScript.Quit 2
End If

' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。

Set service = GetObject("winmgmts:\\.\root\cimv2")
' 処理解説: WMIの Win32_Group を照会し、Name を取得します。
Set groups = service.ExecQuery( _
    "SELECT Name FROM Win32_Group WHERE LocalAccount=True")
groupFound = False
memberFound = False
For Each group In groups
    If StrComp(group.Name, groupName, vbTextCompare) = 0 Then
        groupFound = True
        WScript.Echo "Local group: " & group.Name
        Set members = group.Associators_("Win32_GroupUser")
        For Each member In members
            memberName = ""
            memberDomain = ""
            If Not IsNull(member.Name) Then memberName = CStr(member.Name)
            If Not IsNull(member.Domain) Then memberDomain = member.Domain
            memberLabel = memberName
            If Len(memberDomain) > 0 Then memberLabel = memberDomain & "\" & memberName
            WScript.Echo "Member: " & memberLabel
            separator = InStr(1, userName, "\", vbBinaryCompare)
            If separator > 0 Then
                If StrComp(memberLabel, userName, vbTextCompare) = 0 Then
                    memberFound = True
                End If
            ElseIf StrComp(memberName, userName, vbTextCompare) = 0 Then
                memberFound = True
            End If
        Next
    End If
Next
If Not groupFound Then
    WScript.Echo "Local group was not found."
ElseIf memberFound Then
    WScript.Echo "Requested member is currently present."
Else
    WScript.Echo "Requested member was not found in the group."
End If
WScript.Echo "Preflight only; no group membership was changed."

Function IsSafeName(value)
    Dim expression
    Set expression = New RegExp
    expression.Pattern = "^[A-Za-z0-9._-]+(\\[A-Za-z0-9._-]+)?$"
    IsSafeName = expression.Test(value)
End Function
