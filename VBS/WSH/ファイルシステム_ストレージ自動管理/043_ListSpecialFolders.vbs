' ファイル概要: WScript.Shellが提供するユーザー特殊フォルダーのパスを表示します。
' 実行方法: cscript //nologo 043_ListSpecialFolders.vbs
' 実行結果: WSH特殊フォルダーのパス表示。処理結果や状態はコンソールに表示されます。
' 処理解説: WScript.Shellを使ってWindowsの設定や状態を照会します。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。
Dim shell
Dim folders
Dim name
Set shell = CreateObject("WScript.Shell")
Set folders = shell.SpecialFolders
' 処理: 対象の一覧を1件ずつ処理します。
For Each name In Array("AllUsersDesktop", "AllUsersStartMenu", "AllUsersPrograms", "AllUsersStartup", _
    "Desktop", "Favorites", "Fonts", "MyDocuments", "NetHood", "PrintHood", _
    "Programs", "Recent", "SendTo", "StartMenu", "Startup", "Templates")
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
    WScript.Echo name & vbTab & folders(name)
Next
