' ファイル概要: USBデバイスの名前・製造元・状態を取得する。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo GetUSBDevices.vbs
' 実行結果: USBデバイスの名前・製造元・状態を取得する処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim service
Dim devices
Dim device
Dim found

' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。

Set service = GetObject("winmgmts:\\.\root\cimv2")
' 処理解説: WMIの Win32_PnPEntity を照会し、Name, Manufacturer, Status を取得します。
Set devices = service.ExecQuery( _
    "SELECT Name, Manufacturer, Status FROM Win32_PnPEntity " & _
    "WHERE PNPClass='USB'")

found = False
For Each device In devices
    found = True
    WScript.Echo "Device: " & device.Name
    WScript.Echo "Manufacturer: " & device.Manufacturer
    WScript.Echo "Status: " & device.Status
    WScript.Echo ""
Next
If Not found Then WScript.Echo "No USB devices returned by WMI."
