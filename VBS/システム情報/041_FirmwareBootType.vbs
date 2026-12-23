' ファイル概要: UEFI/レガシーブート方式。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 041_FirmwareBootType.vbs
' 実行結果: UEFI/レガシーブート方式処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim service
Dim systems
Dim system
Dim bootType

' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。

Set service = GetObject("winmgmts:\\.\root\cimv2")
' 処理解説: WMIの Win32_ComputerSystem を照会し、FirmwareType を取得します。
Set systems = service.ExecQuery("SELECT FirmwareType FROM Win32_ComputerSystem")
If systems.Count = 0 Then
    WScript.Echo "FirmwareType is unavailable."
    WScript.Quit 1
End If
For Each system In systems
    If IsNull(system.FirmwareType) Then
        bootType = "Unknown; firmware type was not reported"
    Else
        Select Case system.FirmwareType
        Case 2: bootType = "Legacy BIOS"
        Case 3: bootType = "UEFI"
        Case Else: bootType = "Unknown or unsupported: " & system.FirmwareType
        End Select
    End If
    WScript.Echo "Firmware boot type: " & bootType
Next
