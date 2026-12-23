' ファイル概要: 現在のユーザーの壁紙パスを取得する。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo InspectDesktopWallpaper.vbs
' 実行結果: 現在のユーザーの壁紙パスを取得する処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim registry
Dim result
Dim wallpaper

' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。

Set registry = GetObject("winmgmts:{impersonationLevel=impersonate}!\\.\root\default:StdRegProv")
' 処理解説: 指定した型のレジストリ値をStdRegProvから取得します。
result = registry.GetStringValue(&H80000001, "Control Panel\Desktop", "Wallpaper", wallpaper)
If result <> 0 Then
    WScript.Echo "Wallpaper value unavailable; WMI return code: " & result
    WScript.Quit 1
End If
WScript.Echo "Wallpaper=" & wallpaper
