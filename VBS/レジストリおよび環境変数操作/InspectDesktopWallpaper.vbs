' ファイル概要: 現在のユーザーの壁紙パスを取得する。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo InspectDesktopWallpaper.vbs
' 実行結果: 現在のユーザーの壁紙パスを取得する処理の結果やエラーをコンソールに表示します。

Option Explicit

Dim registry
Dim result
Dim wallpaper
Set registry = GetObject("winmgmts:{impersonationLevel=impersonate}!\\.\root\default:StdRegProv")
' 処理解説: 指定した型のレジストリ値をStdRegProvから取得します。
result = registry.GetStringValue(&H80000001, "Control Panel\Desktop", "Wallpaper", wallpaper)
If result <> 0 Then
    WScript.Echo "Wallpaper value unavailable; WMI return code: " & result
    WScript.Quit 1
End If
WScript.Echo "Wallpaper=" & wallpaper
