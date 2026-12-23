' ファイル概要: ファイアウォールプロファイルの状態を取得する。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo GetFirewallProfileStatus.vbs
' 実行結果: ファイアウォールプロファイルの状態を取得する処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim service
Dim profiles
Dim profile

' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。

Set service = GetObject("winmgmts:\\.\root\standardcimv2")
' 処理解説: WMIの MSFT_NetFirewallProfile を照会し、Name, Enabled を取得します。
Set profiles = service.ExecQuery( _
    "SELECT Name, Enabled FROM MSFT_NetFirewallProfile")

WScript.Echo "Firewall profile" & vbTab & "Enabled"
For Each profile In profiles
    WScript.Echo profile.Name & vbTab & profile.Enabled
Next
