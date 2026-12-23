' ファイル概要: ローカルディスクの容量と空き容量を取得する。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo GetPartitionUsage.vbs
' 実行結果: ローカルディスクの容量と空き容量を取得する処理の結果やエラーをコンソールに表示します。

Option Explicit

Dim service
Dim drives
Dim drive
Dim usedBytes
Dim usedPercent
Set service = GetObject("winmgmts:\\.\root\cimv2")
' 処理解説: WMIの Win32_LogicalDisk を照会し、DeviceID, Size, FreeSpace を取得します。
Set drives = service.ExecQuery( _
    "SELECT DeviceID, Size, FreeSpace FROM Win32_LogicalDisk WHERE DriveType=3")

For Each drive In drives
    If Not IsNull(drive.Size) Then
        If Not IsNull(drive.FreeSpace) Then
            If CDbl(drive.Size) > 0 Then
                usedBytes = CDbl(drive.Size) - CDbl(drive.FreeSpace)
                usedPercent = Round((usedBytes / CDbl(drive.Size)) * 100, 1)
                WScript.Echo drive.DeviceID & " used (bytes): " & usedBytes
                WScript.Echo drive.DeviceID & " free (bytes): " & drive.FreeSpace
                WScript.Echo drive.DeviceID & " usage (%): " & usedPercent
            End If
        End If
    End If
Next
