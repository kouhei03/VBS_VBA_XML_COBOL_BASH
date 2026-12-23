' ファイル概要: ページファイルの構成を取得する。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo GetPageFileInfo.vbs
' 実行結果: ページファイルの構成を取得する処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim service
Dim settings
Dim setting
Dim usages
Dim usage
Dim found

' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。

Set service = GetObject("winmgmts:\\.\root\cimv2")

' 処理解説: WMIの Win32_PageFileSetting を照会し、Name, InitialSize, MaximumSize を取得します。
Set settings = service.ExecQuery( _
    "SELECT Name, InitialSize, MaximumSize FROM Win32_PageFileSetting")
found = False
For Each setting In settings
    found = True
    WScript.Echo "Configured page file: " & setting.Name
    WScript.Echo "Initial size (MB): " & setting.InitialSize
    WScript.Echo "Maximum size (MB): " & setting.MaximumSize
Next
If Not found Then WScript.Echo "No explicit page file settings returned (possibly system-managed)."

' 処理解説: WMIの Win32_PageFileUsage を照会し、Name, AllocatedBaseSize, CurrentUsage, PeakUsage を取得します。
Set usages = service.ExecQuery( _
    "SELECT Name, AllocatedBaseSize, CurrentUsage, PeakUsage FROM Win32_PageFileUsage")
For Each usage In usages
    WScript.Echo "Active page file: " & usage.Name
    WScript.Echo "Allocated size (MB): " & usage.AllocatedBaseSize
    WScript.Echo "Current usage (MB): " & usage.CurrentUsage
    WScript.Echo "Peak usage (MB): " & usage.PeakUsage
Next
