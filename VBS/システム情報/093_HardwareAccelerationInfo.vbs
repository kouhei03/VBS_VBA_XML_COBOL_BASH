' ファイル概要: GPU状態診断（有効/無効を断定できません）。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 093_HardwareAccelerationInfo.vbs
' 実行結果: GPU状態診断（有効/無効を断定できません）処理の結果やエラーをコンソールに表示します。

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
' 処理解説: WMIの Win32_VideoController を照会し、Name, Status, Availability, VideoModeDescription を取得します。
Set adapters = service.ExecQuery("SELECT Name, Status, Availability, VideoModeDescription FROM Win32_VideoController")
For Each adapter In adapters
    WScript.Echo adapter.Name & " Status=" & adapter.Status & " Availability=" & adapter.Availability
    WScript.Echo "VideoModeDescription=" & adapter.VideoModeDescription
Next
WScript.Echo "WMI does not expose a definitive global hardware-acceleration on/off switch."
