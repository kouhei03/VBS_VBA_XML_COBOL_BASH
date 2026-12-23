' ファイル概要: 固定/リムーバブル/ネットワークドライブ判定。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 072_DriveTypeClassification.vbs
' 実行結果: 固定/リムーバブル/ネットワークドライブ判定処理の結果やエラーをコンソールに表示します。

Option Explicit

Dim service
Dim drives
Dim drive
Dim driveTypeName
Set service = GetObject("winmgmts:\\.\root\cimv2")
' 処理解説: WMIの Win32_LogicalDisk を照会し、DeviceID, DriveType, ProviderName を取得します。
Set drives = service.ExecQuery("SELECT DeviceID, DriveType, ProviderName FROM Win32_LogicalDisk")
For Each drive In drives
    Select Case drive.DriveType
        Case 0: driveTypeName = "Unknown"
        Case 1: driveTypeName = "No root directory"
        Case 2: driveTypeName = "Removable"
        Case 3: driveTypeName = "Local fixed disk"
        Case 4: driveTypeName = "Network"
        Case 5: driveTypeName = "CD-ROM"
        Case 6: driveTypeName = "RAM disk"
        Case Else: driveTypeName = "Unrecognized type " & drive.DriveType
    End Select
    WScript.Echo drive.DeviceID & ": " & driveTypeName & " Provider=" & drive.ProviderName
Next
