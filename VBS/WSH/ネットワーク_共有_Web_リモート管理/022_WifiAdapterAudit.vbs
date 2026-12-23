' ファイル概要: Wi-Fiアダプターの接続状態を表示します。プロファイルの読出しや変更はしません。
' 実行方法: cscript //nologo 022_WifiAdapterAudit.vbs
' 実行結果: Wi-Fiアダプター状態照会（プロファイル変更なし）。処理結果や状態はコンソールに表示されます。
' 処理解説: WMIの照会結果を列挙し、条件に一致する情報を処理します。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim service
Dim adapters
Dim adapter
Dim found

' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。

Set service = GetObject("winmgmts:\\.\root\cimv2")
' 処理: WMIの照会結果を処理します。
Set adapters = service.ExecQuery("SELECT Description, NetConnectionID, NetConnectionStatus, MACAddress FROM Win32_NetworkAdapter WHERE PhysicalAdapter=True")
found = False
For Each adapter In adapters
    If InStr(1, adapter.Description & " " & adapter.NetConnectionID, "wi-fi", 1) > 0 Or _
        InStr(1, adapter.Description & " " & adapter.NetConnectionID, "wireless", 1) > 0 Then
    WScript.Echo adapter.Description & vbTab & adapter.NetConnectionID & vbTab & "Status=" & adapter.NetConnectionStatus
    found = True
End If
Next
If Not found Then WScript.Echo "No Wi-Fi adapter reported."
