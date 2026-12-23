' ファイル概要: スマートカードリーダー状態照会。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 143_SmartCardReaderStatus.vbs
' 実行結果: スマートカードリーダー状態照会処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim service
Dim devices
Dim device

' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。

Set service = GetObject("winmgmts:\\.\root\cimv2")
' 処理解説: WMIの Win32_PnPEntity を照会し、Name,PNPClass,Status,PNPDeviceID を取得します。
Set devices = service.ExecQuery("SELECT Name,PNPClass,Status,PNPDeviceID FROM Win32_PnPEntity WHERE PNPClass='SmartCardReader' OR Name LIKE '%smart card%'")
If devices.Count=0 Then WScript.Echo "No smart-card reader device was reported."
For Each device In devices
    WScript.Echo device.Name & " Status=" & device.Status & " PNPClass=" & device.PNPClass
Next
