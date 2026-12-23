' ファイル概要: IP有効NICのIPv4/IPv6接続メトリックを表示します。優先度は変更しません。
' 実行方法: cscript //nologo 046_NicMetricAudit.vbs
' 実行結果: NICメトリック照会（変更なし）。処理結果や状態はコンソールに表示されます。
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
Set adapters = service.ExecQuery("SELECT Description, InterfaceIndex, IPConnectionMetric FROM Win32_NetworkAdapterConfiguration WHERE IPEnabled=True")
For Each adapter In adapters
    WScript.Echo adapter.Description & vbTab & "InterfaceIndex=" & adapter.InterfaceIndex & _
        " Metric=" & adapter.IPConnectionMetric
Next
