' ファイル概要: アプリケーションや周辺機器のレジストリキーの数を確認する。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 206_ConfigurationInventoryAudit.vbs
' 実行結果: アプリケーションや周辺機器のレジストリキーの数を確認する処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。
Dim registry
Dim targets
Dim fields
Dim hiveName
Dim hive
Dim subKey
Dim result
Dim subKeys
Dim valueNames
Dim valueTypes
Dim subkeyCount
Dim valueCount
Dim index

' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。
Set registry = GetObject("winmgmts:{impersonationLevel=impersonate}!\\.\root\default:StdRegProv")

' The inventory reports only key presence and counts, not device IDs or stored values.
targets = Array( _
    "HKCU|Software\Company\ExampleApp", _
    "HKLM|SOFTWARE\Company\ExampleApp\Licensing", _
    "HKLM|SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall", _
    "HKCU|Software\Company\Deployment", _
    "HKLM|SOFTWARE\Company\RegistryAudit", _
    "HKCU|Software\Company\RegistrySnapshots", _
    "HKCU|Software\Microsoft\Windows\CurrentVersion\Explorer\RunMRU", _
    "HKLM|SOFTWARE\Company\ConfigurationSource", _
    "HKLM|SOFTWARE\Company\RegistryChangeAudit", _
    "HKLM|SOFTWARE\Company\RegistryRecovery", _
    "HKLM|SOFTWARE\Policies\Microsoft\Windows", _
    "HKLM|SOFTWARE\Microsoft\InetStp", _
    "HKCR|CLSID", _
    "HKLM|SYSTEM\CurrentControlSet\Services\LanmanServer\Shares", _
    "HKCU|Software\Microsoft\Windows NT\CurrentVersion\Virtualization", _
    "HKLM|SYSTEM\CurrentControlSet\Control\Print\Printers", _
    "HKLM|SYSTEM\CurrentControlSet\Control\Network", _
    "HKCU|Software\Company\Maintenance", _
    "HKLM|SOFTWARE\Microsoft\NET Framework Setup\NDP", _
    "HKLM|SOFTWARE\Policies\Microsoft\Edge\ExtensionInstallForcelist", _
    "HKLM|SOFTWARE\Policies\Google\Chrome\ExtensionInstallForcelist", _
    "HKCU|Software\Microsoft\Windows\CurrentVersion\Internet Settings", _
    "HKLM|SYSTEM\CurrentControlSet\Control\TimeZoneInformation", _
    "HKCU|Software\Microsoft\Windows\CurrentVersion\Explorer\RecentDocs", _
    "HKLM|SYSTEM\CurrentControlSet\Enum\USBSTOR", _
    "HKLM|SYSTEM\CurrentControlSet\Control\Print\Monitors", _
    "HKCU|Software\Microsoft\Windows\CurrentVersion\Themes", _
    "HKLM|SOFTWARE\Company\RegistryOperationLog", _
    "HKLM|SYSTEM\CurrentControlSet\Control\Session Manager\Environment", _
    "HKCU|Environment", _
    "HKLM|SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall", _
    "HKLM|SOFTWARE\Microsoft\Windows NT\CurrentVersion", _
    "HKLM|SOFTWARE\Microsoft\Windows\CurrentVersion\Policies", _
    "HKCU|Software\Microsoft\Windows\CurrentVersion\Policies", _
    "HKLM|SYSTEM\CurrentControlSet\Control\Print\Printers" _
)

For index = 0 To UBound(targets)
    fields = Split(targets(index), "|")
    hiveName = fields(0)
    subKey = fields(1)

    ' 処理解説: 入力されたハイブ名をStdRegProvで使用する定数に対応付けます。
    Select Case hiveName
        Case "HKCR": hive = &H80000000
        Case "HKCU": hive = &H80000001
        Case "HKLM": hive = &H80000002
        Case "HKU": hive = &H80000003
        Case "HKCC": hive = &H80000005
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

    ' 処理解説: 指定キーの直下のサブキーを列挙します。再帰的な走査ではありません。
    result = registry.EnumKey(hive, subKey, subKeys)
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
    If result = 0 Then
        subkeyCount = 0
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
        If IsArray(subKeys) Then subkeyCount = UBound(subKeys) + 1

        ' 処理解説: 指定キーの値名と型を列挙します。値データはこの操作では取得しません。
        result = registry.EnumValues(hive, subKey, valueNames, valueTypes)
        valueCount = 0
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
        If result = 0 And IsArray(valueNames) Then valueCount = UBound(valueNames) + 1
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
        If result <> 0 Then
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
            WScript.Echo hiveName & "\" & subKey & " present; values unavailable (WMI return code " & result & ")"
        Else
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
            WScript.Echo hiveName & "\" & subKey & " present; subkeys=" & subkeyCount & "; values=" & valueCount
        End If
    ElseIf result = 2 Then
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
        WScript.Echo hiveName & "\" & subKey & " not present"
    Else
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
        WScript.Echo hiveName & "\" & subKey & " unavailable (WMI return code " & result & ")"
    End If
Next

' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
WScript.Echo "Audit only: no registry data was modified, deleted, exported, or restored."
