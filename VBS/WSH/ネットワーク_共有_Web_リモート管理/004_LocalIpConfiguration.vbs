' ファイル概要: ローカルの有効なネットワークインターフェースのIPv4設定を表示します。
' 実行方法: cscript //nologo 004_LocalIpConfiguration.vbs
' 実行結果: ローカルIP・サブネット・ゲートウェイ表示。処理結果や状態はコンソールに表示されます。
' 処理解説: WMIの照会結果を列挙し、条件に一致する情報を処理します。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim service
Dim adapters
Dim adapter
Dim addresses
Dim masks
Dim gateways
Dim i
Dim gatewayText

' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。

Set service = GetObject("winmgmts:\\.\root\cimv2")
' 処理: WMIの照会結果を処理します。
Set adapters = service.ExecQuery("SELECT Description, IPAddress, IPSubnet, DefaultIPGateway, MACAddress FROM Win32_NetworkAdapterConfiguration WHERE IPEnabled=True")
For Each adapter In adapters
    addresses = SafeArrayText(adapter.IPAddress)
    masks = SafeArrayText(adapter.IPSubnet)
    gateways = SafeArrayText(adapter.DefaultIPGateway)
    WScript.Echo "Adapter=" & adapter.Description
    WScript.Echo "IPv4/IPv6=" & addresses
    WScript.Echo "Subnet=" & masks
    WScript.Echo "Gateway=" & gateways
Next

Function SafeArrayText(values)
    Dim item
    Dim result
    result = ""
    If IsNull(values) Then
        SafeArrayText = "(none)"
        Exit Function
    End If
    For Each item In values
        If result <> "" Then result = result & ", "
        result = result & item
    Next
    SafeArrayText = result
End Function
