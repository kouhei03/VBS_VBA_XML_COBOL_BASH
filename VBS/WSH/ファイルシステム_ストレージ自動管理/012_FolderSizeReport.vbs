' ファイル概要: 指定フォルダー以下のファイル数と合計サイズを表示します。
' 実行方法: Usage: cscript //nologo 012_FolderSizeReport.vbs <folder> [threshold-bytes]
' 実行結果: 再帰的なファイル数・合計サイズ集計と任意の閾値警告。処理結果や状態はコンソールに表示されます。
' 処理解説: FileSystemObjectで対象パスを確認し、ファイルやフォルダーを処理します。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim fso
Dim root
Dim fileCount
Dim totalBytes
Dim threshold
' 引数の数を検証し、誤った呼び出しではUsageを表示して終了します。
If WScript.Arguments.Count < 1 Or WScript.Arguments.Count > 2 Then
    WScript.Echo "Usage: cscript //nologo 012_FolderSizeReport.vbs <folder> [threshold-bytes]"
    WScript.Quit 2
End If

' =========================
' ファイルシステムオブジェクト初期化ブロック
' =========================
' 詳細設定: CreateObjectでFileSystemObjectを生成し、パス解決、存在確認、読込、書込、コピー、移動、削除を行います。

Set fso = CreateObject("Scripting.FileSystemObject")
root = fso.GetAbsolutePathName(WScript.Arguments(0))
If Not fso.FolderExists(root) Then WScript.Quit 2
threshold = -1
If WScript.Arguments.Count = 2 Then
    If Not IsNumeric(WScript.Arguments(1)) Then WScript.Quit 2
    threshold = CDbl(WScript.Arguments(1))
    If threshold < 0 Then WScript.Quit 2
End If
fileCount = 0
totalBytes = CDbl(0)
ScanFolder fso.GetFolder(root)
WScript.Echo "Files=" & fileCount & " Bytes=" & totalBytes
If threshold >= 0 And totalBytes > threshold Then
    WScript.Echo "WARNING: total size exceeds " & threshold & " bytes."
    WScript.Quit 1
End If

Sub ScanFolder(folder)
    Dim file
    Dim child
    ' 処理: 対象の一覧を1件ずつ確認します。
    For Each file In folder.Files
        fileCount = fileCount + 1
        totalBytes = totalBytes + CDbl(file.Size)
    Next
    For Each child In folder.SubFolders
        If (child.Attributes And 1024) = 0 Then ScanFolder child
    Next
End Sub
