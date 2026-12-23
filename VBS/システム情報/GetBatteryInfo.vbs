' ファイル概要: バッテリーの残量と状態を取得する。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo GetBatteryInfo.vbs
' 実行結果: バッテリーの残量と状態を取得する処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim service
Dim batteries
Dim battery
Dim found
Dim batteryState

' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。

Set service = GetObject("winmgmts:\\.\root\cimv2")
' 処理解説: WMIの Win32_Battery を照会し、EstimatedChargeRemaining, BatteryStatus, Status を取得します。
Set batteries = service.ExecQuery( _
    "SELECT EstimatedChargeRemaining, BatteryStatus, Status FROM Win32_Battery")

found = False
For Each battery In batteries
    found = True
    Select Case battery.BatteryStatus
    Case 1: batteryState = "Other"
    Case 2: batteryState = "Unknown"
    Case 3: batteryState = "Fully charged"
    Case 4: batteryState = "Low"
    Case 5: batteryState = "Critical"
    Case 6: batteryState = "Charging"
    Case 7: batteryState = "Charging and high"
    Case 8: batteryState = "Charging and low"
    Case 9: batteryState = "Charging and critical"
    Case 10: batteryState = "Undefined"
    Case 11: batteryState = "Partially charged"
    Case Else: batteryState = "Not reported"
    End Select
    WScript.Echo "Charge remaining (%): " & battery.EstimatedChargeRemaining
    WScript.Echo "Battery state: " & batteryState
    WScript.Echo "Health/status: " & battery.Status
Next
If Not found Then WScript.Echo "No battery reported (or battery data is unavailable)."
