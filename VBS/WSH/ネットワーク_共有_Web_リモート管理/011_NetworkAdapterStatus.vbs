' ファイル概要: ローカルネットワークアダプターの接続状態を表示します。有効・無効化は行いません。
' 実行方法: cscript //nologo 011_NetworkAdapterStatus.vbs
' 実行結果: ローカルNIC状態照会。処理結果や状態はコンソールに表示されます。
' 処理解説: WMIの照会結果を列挙し、条件に一致する情報を処理します。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim service
Dim adapters
Dim adapter

' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。

Set service = GetObject("winmgmts:\\.\root\cimv2")
' 処理: WMIの照会結果を処理します。
Set adapters = service.ExecQuery("SELECT Description, NetConnectionID, NetConnectionStatus, MACAddress FROM Win32_NetworkAdapter WHERE PhysicalAdapter=True")
For Each adapter In adapters
    WScript.Echo adapter.Description & vbTab & adapter.NetConnectionID & vbTab & _
        "Status=" & adapter.NetConnectionStatus & vbTab & "MAC=" & adapter.MACAddress
Next
