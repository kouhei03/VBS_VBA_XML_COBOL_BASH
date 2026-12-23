' ファイル概要: VPNを含むローカルネットワークアダプター状態を照会します。再接続はしません。
' 実行方法: cscript //nologo 017_VpnAdapterAudit.vbs
' 実行結果: VPN関連アダプター状態確認。処理結果や状態はコンソールに表示されます。
' 処理解説: WMIの照会結果を列挙し、条件に一致する情報を処理します。
Option Explicit

Dim service
Dim adapters
Dim adapter
Dim found
Set service = GetObject("winmgmts:\\.\root\cimv2")
' 処理: WMIの照会結果を処理します。
Set adapters = service.ExecQuery("SELECT Description, NetConnectionID, NetConnectionStatus FROM Win32_NetworkAdapter WHERE PhysicalAdapter=False")
found = False
For Each adapter In adapters
    If InStr(1, adapter.Description & " " & adapter.NetConnectionID, "vpn", 1) > 0 Then
        WScript.Echo adapter.Description & vbTab & adapter.NetConnectionID & vbTab & "Status=" & adapter.NetConnectionStatus
        found = True
    End If
Next
If Not found Then WScript.Echo "No VPN-named virtual adapter reported."
