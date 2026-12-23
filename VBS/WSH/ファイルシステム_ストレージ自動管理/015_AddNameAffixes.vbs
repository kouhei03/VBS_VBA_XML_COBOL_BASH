' ファイル概要: 指定フォルダー直下のファイル名に接頭辞／接尾辞を付けます。衝突があれば中止します。
' 実行方法: Usage: cscript //nologo 015_AddNameAffixes.vbs <folder> <prefix> <suffix> [APPLY]
' 実行結果: ファイル名への接頭辞・接尾辞追加。処理結果や状態はコンソールに表示されます。
' 処理解説: FileSystemObjectで対象パスを確認し、ファイルやフォルダーを処理します。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim fso
Dim root
Dim prefix
Dim suffix
Dim mode
Dim folder
Dim file
Dim target
Dim collision
' 引数の数を検証し、誤った呼び出しではUsageを表示して終了します。
If WScript.Arguments.Count < 3 Or WScript.Arguments.Count > 4 Then
    WScript.Echo "Usage: cscript //nologo 015_AddNameAffixes.vbs <folder> <prefix> <suffix> [APPLY]"
    WScript.Quit 2
End If

' =========================
' ファイルシステムオブジェクト初期化ブロック
' =========================
' 詳細設定: CreateObjectでFileSystemObjectを生成し、パス解決、存在確認、読込、書込、コピー、移動、削除を行います。

Set fso = CreateObject("Scripting.FileSystemObject")
root = fso.GetAbsolutePathName(WScript.Arguments(0))
prefix = WScript.Arguments(1)
suffix = WScript.Arguments(2)
mode = ""
If WScript.Arguments.Count = 4 Then mode = UCase(WScript.Arguments(3))
If Not fso.FolderExists(root) Or (mode <> "" And mode <> "APPLY") Then WScript.Quit 2
Set folder = fso.GetFolder(root)
collision = False
' 処理: 対象の一覧を1件ずつ処理します。
For Each file In folder.Files
    target = fso.BuildPath(root, prefix & fso.GetBaseName(file.Name) & suffix)
    If fso.GetExtensionName(file.Name) <> "" Then target = target & "." & fso.GetExtensionName(file.Name)
    If fso.FileExists(target) Then collision = True
Next
If collision Then
    WScript.Echo "A target name already exists; no files were renamed."
    WScript.Quit 1
End If
For Each file In folder.Files
    target = fso.BuildPath(root, prefix & fso.GetBaseName(file.Name) & suffix)
    If fso.GetExtensionName(file.Name) <> "" Then target = target & "." & fso.GetExtensionName(file.Name)
    WScript.Echo file.Name & " -> " & fso.GetFileName(target)
    If mode = "APPLY" Then file.Name = fso.GetFileName(target)
Next
If mode <> "APPLY" Then WScript.Echo "Preview only; append APPLY to rename."
