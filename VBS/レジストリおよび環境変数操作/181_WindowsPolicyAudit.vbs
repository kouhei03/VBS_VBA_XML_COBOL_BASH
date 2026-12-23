' ファイル概要: Windowsのポリシー・セキュリティ設定を確認する。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 181_WindowsPolicyAudit.vbs
' 実行結果: Windowsのポリシー・セキュリティ設定を確認する処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。
Dim registry
Dim checks
Dim fields
Dim hiveName
Dim hive
Dim subKey
Dim valueName
Dim dataType
Dim result
Dim data
Dim index
Dim displayValue

' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。
Set registry = GetObject("winmgmts:{impersonationLevel=impersonate}!\\.\root\default:StdRegProv")

' Each entry is hive|key|value|DWORD-or-STRING. Only selected policy state is reported.
checks = Array( _
    "HKCU|Software\Policies\Microsoft\Windows\Explorer|DisableNotificationCenter|DWORD", _
    "HKLM|SOFTWARE\Policies\Microsoft\Windows\Personalization|NoLockScreen|DWORD", _
    "HKLM|SOFTWARE\Policies\Microsoft\Windows\AppPrivacy|LetAppsRunInBackground|DWORD", _
    "HKLM|SOFTWARE\Microsoft\Windows\CurrentVersion\Policies\Explorer|NoDriveTypeAutoRun|DWORD", _
    "HKCU|Software\Microsoft\Windows\CurrentVersion\Policies\Explorer|NoSaveSettings|DWORD", _
    "HKCU|Software\Microsoft\Windows\CurrentVersion\Policies\Explorer|NoSetFolders|DWORD", _
    "HKCU|Software\Microsoft\Windows\CurrentVersion\Policies\Explorer\DisallowCpl||KEY", _
    "HKLM|SOFTWARE\Policies\Microsoft\Edge|HideFirstRunExperience|DWORD", _
    "HKCU|Software\Microsoft\Windows\CurrentVersion\Themes\Personalize|AppsUseLightTheme|DWORD", _
    "HKCU|Software\Microsoft\Windows\CurrentVersion\Themes\Personalize|SystemUsesLightTheme|DWORD", _
    "HKCU|Software\Microsoft\Windows\CurrentVersion\Search|SearchboxTaskbarMode|DWORD", _
    "HKCU|Software\Microsoft\Windows\CurrentVersion\Explorer\CabinetState|FullPath|DWORD", _
    "HKCU|Software\Microsoft\Windows\CurrentVersion\Explorer\VisualEffects|VisualFXSetting|DWORD", _
    "HKLM|SOFTWARE\Microsoft\Windows NT\CurrentVersion\Winlogon|AutoAdminLogon|STRING", _
    "HKCU|Control Panel\Desktop|ScreenSaveActive|STRING", _
    "HKLM|SYSTEM\CurrentControlSet\Control\Terminal Server|fDenyTSConnections|DWORD", _
    "HKLM|SOFTWARE\Policies\Microsoft\Windows Defender\Spynet|SpynetReporting|DWORD", _
    "HKLM|SOFTWARE\Policies\Microsoft\WindowsFirewall\DomainProfile|DisableNotifications|DWORD", _
    "HKLM|SOFTWARE\Policies\Microsoft\WindowsFirewall\StandardProfile|DisableNotifications|DWORD", _
    "HKCU|Software\Policies\Microsoft\Windows\WindowsUpdate|DisableWindowsUpdateAccess|DWORD", _
    "HKLM|SOFTWARE\Policies\Microsoft\Windows\WindowsUpdate\AU|NoAutoRebootWithLoggedOnUsers|DWORD", _
    "HKLM|SYSTEM\CurrentControlSet\Control\Lsa|EveryoneIncludesAnonymous|DWORD", _
    "HKLM|SYSTEM\CurrentControlSet\Control\Power|HiberbootEnabled|DWORD", _
    "HKLM|SOFTWARE\Policies\Microsoft\Windows\System|EnableSmartScreen|DWORD", _
    "HKCU|Software\Microsoft\Windows\CurrentVersion\Policies\System|DisableTaskMgr|DWORD" _
)

For index = 0 To UBound(checks)
    fields = Split(checks(index), "|")
    hiveName = fields(0)
    subKey = fields(1)
    valueName = fields(2)
    dataType = fields(3)

    ' 処理解説: 入力されたハイブ名をStdRegProvで使用する定数に対応付けます。
    Select Case hiveName
        Case "HKCU": hive = &H80000001
        Case "HKLM": hive = &H80000002
        Case Else
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
            WScript.Echo "Internal error: unsupported hive " & hiveName
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 正常終了または検証失敗時の終了コードを設定し、呼び出し元へ処理結果を伝えてスクリプトを停止します。
            WScript.Quit 1
    End Select

' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
    If dataType = "KEY" Then
        ' 処理解説: 指定キーの直下のサブキーを列挙します。再帰的な走査ではありません。
        result = registry.EnumKey(hive, subKey, data)
    ElseIf dataType = "DWORD" Then
        ' 処理解説: 指定した型のレジストリ値をStdRegProvから取得します。
        result = registry.GetDWORDValue(hive, subKey, valueName, data)
    Else
        result = registry.GetStringValue(hive, subKey, valueName, data)
    End If

    displayValue = "unavailable (WMI return code " & result & ")"
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
    If result = 0 Then
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
        If dataType = "KEY" Then
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
            If IsArray(data) Then
                displayValue = "configured entries=" & (UBound(data) + 1)
            Else
                displayValue = "configured entries=0"
            End If
        ElseIf dataType = "STRING" Then
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
            If Len(CStr(data)) = 0 Then
                displayValue = "present (value omitted)"
            Else
                displayValue = "present (value omitted; length=" & Len(CStr(data)) & ")"
            End If
        Else
            displayValue = CStr(data)
        End If
    ElseIf result = 2 Then
        displayValue = "not configured"
    End If

' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
    WScript.Echo hiveName & "\" & subKey & "\" & valueName & " = " & displayValue
Next

' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
WScript.Echo "Audit only: policy values were not changed."
