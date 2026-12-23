' ファイル概要: モニター物理情報。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 092_MonitorPhysicalInfo.vbs
' 実行結果: モニター物理情報処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim service
Dim monitors
Dim monitor
Dim fieldName
Dim values
Dim code
Dim decoded
Dim i

' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。

Set service = GetObject("winmgmts:\\.\root\wmi")
' 処理解説: WMIの WmiMonitorID を照会し、ManufacturerName, ProductCodeID, SerialNumberID, UserFriendlyName を取得します。
Set monitors = service.ExecQuery("SELECT ManufacturerName, ProductCodeID, SerialNumberID, UserFriendlyName FROM WmiMonitorID")
If monitors.Count = 0 Then WScript.Echo "No monitor identification data returned."
For Each monitor In monitors
    For Each fieldName In Array("ManufacturerName", "ProductCodeID", "SerialNumberID", "UserFriendlyName")
        values = monitor.Properties_.Item(fieldName).Value
        decoded = ""
        If IsArray(values) Then
            For Each code In values
                If CLng(code) <> 0 Then decoded = decoded & ChrW(CLng(code))
            Next
        End If
        WScript.Echo fieldName & ": " & decoded
    Next
Next
