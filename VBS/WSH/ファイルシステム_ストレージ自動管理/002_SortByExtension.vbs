' ファイル概要: 拡張子別にファイルを移動します。APPLYを指定するまでプレビューのみです。
' 実行方法: Usage: cscript //nologo 002_SortByExtension.vbs <source-folder> <destination-folder> [APPLY]
' 実行結果: 拡張子別フォルダーへの振り分け。処理結果や状態はコンソールに表示されます。
' 処理解説: FileSystemObjectで対象パスを確認し、ファイルやフォルダーを処理します。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim fso
Dim sourceFolder
Dim destination
Dim mode
Dim file
Dim ext
Dim target
Dim newPath
Dim i
' 引数の数を検証し、誤った呼び出しではUsageを表示して終了します。
If WScript.Arguments.Count < 2 Or WScript.Arguments.Count > 3 Then
    WScript.Echo "Usage: cscript //nologo 002_SortByExtension.vbs <source-folder> <destination-folder> [APPLY]"
    WScript.Quit 2
End If

' =========================
' ファイルシステムオブジェクト初期化ブロック
' =========================
' 詳細設定: CreateObjectでFileSystemObjectを生成し、パス解決、存在確認、読込、書込、コピー、移動、削除を行います。

Set fso = CreateObject("Scripting.FileSystemObject")
sourceFolder = fso.GetAbsolutePathName(WScript.Arguments(0))
destination = fso.GetAbsolutePathName(WScript.Arguments(1))
mode = ""
If WScript.Arguments.Count = 3 Then mode = UCase(WScript.Arguments(2))
If Not fso.FolderExists(sourceFolder) Then
    WScript.Echo "Source folder not found."
    WScript.Quit 1
End If
If mode <> "" And mode <> "APPLY" Then
    WScript.Echo "The only accepted mode is APPLY."
    WScript.Quit 2
End If
If Not fso.FolderExists(destination) And mode = "APPLY" Then fso.CreateFolder destination
' 処理: 対象の一覧を1件ずつ処理します。
For Each file In fso.GetFolder(sourceFolder).Files
    ext = fso.GetExtensionName(file.Name)
    If ext = "" Then ext = "_no_extension"
    target = fso.BuildPath(destination, LCase(ext))
    If Not fso.FolderExists(target) Then
        If mode = "APPLY" Then fso.CreateFolder target
    End If
    newPath = fso.BuildPath(target, file.Name)
    i = 1
    Do While fso.FileExists(newPath)
        If fso.GetExtensionName(file.Name) = "" Then
            newPath = fso.BuildPath(target, fso.GetBaseName(file.Name) & "_" & i)
        Else
            newPath = fso.BuildPath(target, fso.GetBaseName(file.Name) & "_" & i & "." & fso.GetExtensionName(file.Name))
        End If
        i = i + 1
    Loop
    WScript.Echo file.Path & " -> " & newPath
    ' 処理: 対象を移動します。
    If mode = "APPLY" Then file.Move newPath
Next
If mode <> "APPLY" Then WScript.Echo "Preview only; append APPLY to move files."
