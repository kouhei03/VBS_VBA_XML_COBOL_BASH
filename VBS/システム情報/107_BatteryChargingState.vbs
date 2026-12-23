' ファイル概要: バッテリー充電状態。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 107_BatteryChargingState.vbs
' 実行結果: バッテリー充電状態処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。
Dim service
Dim batteries
Dim battery
Dim stateName
' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。
Set service = GetObject("winmgmts:\\.\root\cimv2")
' 処理解説: WMIの Win32_Battery を照会し、DeviceID, BatteryStatus, EstimatedChargeRemaining, Status を取得します。
Set batteries = service.ExecQuery("SELECT DeviceID, BatteryStatus, EstimatedChargeRemaining, Status FROM Win32_Battery")
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
If batteries.Count = 0 Then
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
    WScript.Echo "No battery reported by WMI."
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 正常終了または検証失敗時の終了コードを設定し、呼び出し元へ処理結果を伝えてスクリプトを停止します。
    WScript.Quit 0
End If
' =========================
' コレクション反復ブロック
' =========================
' 詳細設定: 取得したコレクションの各要素を順番に処理し、表示、判定、集計、または出力を行います。
For Each battery In batteries
    Select Case battery.BatteryStatus
        Case 1: stateName = "Other"
        Case 2: stateName = "Unknown"
        Case 3: stateName = "Fully charged"
        Case 4: stateName = "Low"
        Case 5: stateName = "Critical"
        Case 6: stateName = "Charging"
        Case 7: stateName = "Charging and high"
        Case 8: stateName = "Charging and low"
        Case 9: stateName = "Charging and critical"
        Case 10: stateName = "Undefined"
        Case 11: stateName = "Partially charged"
        Case Else: stateName = "Unreported status " & battery.BatteryStatus
    End Select
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
    WScript.Echo battery.DeviceID & ": " & stateName
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
    WScript.Echo "Remaining percent=" & battery.EstimatedChargeRemaining & " WMI status=" & battery.Status
Next
