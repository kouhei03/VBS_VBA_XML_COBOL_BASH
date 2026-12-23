' ファイル概要: 指定フォルダー以下を走査し、絶対パスが指定文字数を超える項目を表示します。
' 実行方法: Usage: cscript //nologo 032_FindLongPaths.vbs <folder> <max-character-count>
' 実行結果: 指定長を超えるパスの検出。処理結果や状態はコンソールに表示されます。
' 処理解説: FileSystemObjectで対象パスを確認し、ファイルやフォルダーを処理します。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim fso
Dim root
Dim limit
' 引数の数を検証し、誤った呼び出しではUsageを表示して終了します。
If WScript.Arguments.Count <> 2 Then
    WScript.Echo "Usage: cscript //nologo 032_FindLongPaths.vbs <folder> <max-character-count>"
    WScript.Quit 2
End If
If Not IsNumeric(WScript.Arguments(1)) Then
    WScript.Echo "Maximum path length must be numeric."
    WScript.Quit 2
End If

' =========================
' ファイルシステムオブジェクト初期化ブロック
' =========================
' 詳細設定: CreateObjectでFileSystemObjectを生成し、パス解決、存在確認、読込、書込、コピー、移動、削除を行います。

Set fso = CreateObject("Scripting.FileSystemObject")
root = fso.GetAbsolutePathName(WScript.Arguments(0))
If CDbl(WScript.Arguments(1)) < 1 Or CDbl(WScript.Arguments(1)) > 32767 Then WScript.Quit 2
limit = CLng(WScript.Arguments(1))
If Not fso.FolderExists(root) Or limit < 1 Then WScript.Quit 2
ScanFolder fso.GetFolder(root)

Sub ScanFolder(folder)
    Dim file
    Dim child
    ' 処理: 対象の一覧を1件ずつ確認します。
    For Each file In folder.Files
        If Len(file.Path) > limit Then WScript.Echo Len(file.Path) & vbTab & file.Path
    Next
    For Each child In folder.SubFolders
        If Len(child.Path) > limit Then WScript.Echo Len(child.Path) & vbTab & child.Path
        If (child.Attributes And 1024) = 0 Then ScanFolder child
    Next
End Sub
