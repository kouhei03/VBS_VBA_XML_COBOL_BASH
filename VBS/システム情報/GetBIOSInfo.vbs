' ファイル概要: BIOSの製造元・バージョン・公開日を取得する。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo GetBIOSInfo.vbs
' 実行結果: BIOSの製造元・バージョン・公開日を取得する処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim service
Dim bioses
Dim bios

' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。

Set service = GetObject("winmgmts:\\.\root\cimv2")
' 処理解説: WMIの Win32_BIOS を照会し、Manufacturer, SMBIOSBIOSVersion, ReleaseDate を取得します。
Set bioses = service.ExecQuery( _
    "SELECT Manufacturer, SMBIOSBIOSVersion, ReleaseDate FROM Win32_BIOS")

For Each bios In bioses
    WScript.Echo "Manufacturer: " & bios.Manufacturer
    WScript.Echo "Version: " & bios.SMBIOSBIOSVersion
    WScript.Echo "Release date (WMI format): " & bios.ReleaseDate
Next
