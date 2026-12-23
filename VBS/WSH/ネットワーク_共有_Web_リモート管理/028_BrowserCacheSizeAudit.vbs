' ファイル概要: 一般的なブラウザキャッシュフォルダーの存在とサイズだけを確認します。削除しません。
' 実行方法: cscript //nologo 028_BrowserCacheSizeAudit.vbs
' 実行結果: 代表的キャッシュのサイズ確認（削除なし）。処理結果や状態はコンソールに表示されます。
' 処理解説: FileSystemObjectで対象パスを確認し、ファイルやフォルダーを処理します。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim fso
Dim shell
Dim appData
Dim localAppData

' =========================
' ファイルシステムオブジェクト初期化ブロック
' =========================
' 詳細設定: CreateObjectでFileSystemObjectを生成し、パス解決、存在確認、読込、書込、コピー、移動、削除を行います。

Set fso = CreateObject("Scripting.FileSystemObject")
Set shell = CreateObject("WScript.Shell")
appData = shell.ExpandEnvironmentStrings("%APPDATA%")
localAppData = shell.ExpandEnvironmentStrings("%LOCALAPPDATA%")
ReportFolder fso.BuildPath(localAppData, "Google\Chrome\User Data\Default\Cache")
ReportFolder fso.BuildPath(localAppData, "Microsoft\Edge\User Data\Default\Cache")
ReportExists fso.BuildPath(appData, "Mozilla\Firefox\Profiles")
WScript.Echo "Audit only; browser data was not modified."

Sub ReportFolder(path)
    If fso.FolderExists(path) Then
        WScript.Echo path & vbTab & "Bytes=" & FolderBytes(fso.GetFolder(path))
    Else
        WScript.Echo path & vbTab & "(not found)"
    End If
End Sub

Sub ReportExists(path)
    If fso.FolderExists(path) Then
        WScript.Echo path & vbTab & "(profiles folder exists; size not traversed)"
    Else
        WScript.Echo path & vbTab & "(not found)"
    End If
End Sub

Function FolderBytes(folder)
    Dim file
    Dim child
    Dim total
    total = CDbl(0)
    ' 処理: 対象の一覧を1件ずつ処理します。
    For Each file In folder.Files
        total = total + CDbl(file.Size)
    Next
    For Each child In folder.SubFolders
        If (child.Attributes And 1024) = 0 Then total = total + FolderBytes(child)
    Next
    FolderBytes = total
End Function
