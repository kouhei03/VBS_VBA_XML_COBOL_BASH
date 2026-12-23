' ファイル概要: ユーザープロファイルのパスと状態を列挙する。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 184_UserProfilePathStatus.vbs
' 実行結果: ユーザープロファイルのパスと状態を列挙する処理の結果やエラーをコンソールに表示します。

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

Set service = GetObject("winmgmts:\\.\root\cimv2")
' 処理解説: WMIの Win32_UserProfile を照会し、SID, LocalPath, Loaded, Special を取得します。
Set profiles = service.ExecQuery( _
    "SELECT SID, LocalPath, Loaded, Special FROM Win32_UserProfile")
WScript.Echo "SID" & vbTab & "Path" & vbTab & "Loaded" & vbTab & "Special"
For Each profile In profiles
    WScript.Echo profile.SID & vbTab & profile.LocalPath & vbTab & _
        profile.Loaded & vbTab & profile.Special
Next
