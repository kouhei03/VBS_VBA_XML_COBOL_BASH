' ファイル概要: ユーザープロファイルのSIDとハイブの状態を確認する。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo InspectUserProfileHives.vbs
' 実行結果: ユーザープロファイルのSIDとハイブの状態を確認する処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim service
Dim profiles
Dim profile
Dim fso
Dim hivePath
Dim hiveExists

' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。

Set service = GetObject("winmgmts:{impersonationLevel=impersonate}!\\.\root\cimv2")

' =========================
' ファイルシステムオブジェクト初期化ブロック
' =========================
' 詳細設定: CreateObjectでFileSystemObjectを生成し、パス解決、存在確認、読込、書込、コピー、移動、削除を行います。

Set fso = CreateObject("Scripting.FileSystemObject")
' 処理解説: WMIの Win32_UserProfile を照会し、SID, LocalPath, Loaded を取得します。
Set profiles = service.ExecQuery("SELECT SID, LocalPath, Loaded FROM Win32_UserProfile WHERE Special = FALSE")
For Each profile In profiles
    hivePath = profile.LocalPath & "\NTUSER.DAT"
    hiveExists = fso.FileExists(hivePath)
    WScript.Echo "SID=" & profile.SID & " Loaded=" & profile.Loaded & " NTUSER.DAT exists=" & hiveExists
Next
WScript.Echo "No user hive was loaded, edited, or removed."
