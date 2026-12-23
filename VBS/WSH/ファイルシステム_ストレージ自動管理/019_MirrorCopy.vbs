' ファイル概要: 共有先へ新規／更新ファイルをコピーします。宛先の余分なファイルは削除しません。
' 実行方法: Usage: cscript //nologo 019_MirrorCopy.vbs <source-folder> <destination-folder> [APPLY]
' 実行結果: 更新ファイルの再帰コピー（宛先の余分なファイルは保持）。処理結果や状態はコンソールに表示されます。
' 処理解説: FileSystemObjectで対象パスを確認し、ファイルやフォルダーを処理します。
' 補足: APPLY指定時のみ実行し、更新時は既存宛先を上書きします。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。
Dim fso
Dim source
Dim destination
Dim mode
' 引数の数を検証し、誤った呼び出しではUsageを表示して終了します。
If WScript.Arguments.Count < 2 Or WScript.Arguments.Count > 3 Then
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
    WScript.Echo "Usage: cscript //nologo 019_MirrorCopy.vbs <source-folder> <destination-folder> [APPLY]"
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 正常終了または検証失敗時の終了コードを設定し、呼び出し元へ処理結果を伝えてスクリプトを停止します。
    WScript.Quit 2
End If
' =========================
' ファイルシステムオブジェクト初期化ブロック
' =========================
' 詳細設定: CreateObjectでFileSystemObjectを生成し、パス解決、存在確認、読込、書込、コピー、移動、削除を行います。
Set fso = CreateObject("Scripting.FileSystemObject")
source = fso.GetAbsolutePathName(WScript.Arguments(0))
destination = fso.GetAbsolutePathName(WScript.Arguments(1))
mode = ""
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
If WScript.Arguments.Count = 3 Then mode = UCase(WScript.Arguments(2))
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 正常終了または検証失敗時の終了コードを設定し、呼び出し元へ処理結果を伝えてスクリプトを停止します。
If Not fso.FolderExists(source) Or IsSameOrChild(destination, source) Or (mode <> "" And mode <> "APPLY") Then WScript.Quit 2
MirrorFolder fso.GetFolder(source), destination
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
If mode <> "APPLY" Then WScript.Echo "Preview only; append APPLY to copy."
' =========================
' 関数・プロシージャブロック
' =========================
' 詳細設定: 処理を再利用可能な単位に分離し、引数と戻り値、副作用の範囲を明確にします。
Sub MirrorFolder(sourceFolder, destinationPath)
    Dim file
    Dim child
    Dim target
    Dim copied
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
    If mode = "APPLY" And Not fso.FolderExists(destinationPath) Then fso.CreateFolder destinationPath
    ' 処理: 対象の一覧を1件ずつ処理します。
    For Each file In sourceFolder.Files
        target = fso.BuildPath(destinationPath, file.Name)
        copied = Not fso.FileExists(target)
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
        If Not copied Then
            copied = file.Size <> fso.GetFile(target).Size Or file.DateLastModified > fso.GetFile(target).DateLastModified
        End If
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
        If copied Then
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
            WScript.Echo file.Path & " -> " & target
            ' 処理: 対象をコピーします。
            If mode = "APPLY" Then fso.CopyFile file.Path, target, True
        End If
    Next
' =========================
' コレクション反復ブロック
' =========================
' 詳細設定: 取得したコレクションの各要素を順番に処理し、表示、判定、集計、または出力を行います。
    For Each child In sourceFolder.SubFolders
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
        If (child.Attributes And 1024) = 0 Then MirrorFolder child, fso.BuildPath(destinationPath, child.Name)
    Next
End Sub
' =========================
' 関数・プロシージャブロック
' =========================
' 詳細設定: 処理を再利用可能な単位に分離し、引数と戻り値、副作用の範囲を明確にします。
Function IsSameOrChild(path, parentPath)
    Dim normalizedPath
    Dim normalizedParent
    normalizedPath = LCase(path)
    normalizedParent = LCase(parentPath)
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
    If Right(normalizedPath, 1) = "\" And Len(normalizedPath) > 3 Then normalizedPath = Left(normalizedPath, Len(normalizedPath) - 1)
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
    If Right(normalizedParent, 1) = "\" And Len(normalizedParent) > 3 Then normalizedParent = Left(normalizedParent, Len(normalizedParent) - 1)
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
    If normalizedPath = normalizedParent Then
        IsSameOrChild = True
    ElseIf Right(normalizedParent, 1) = "\" Then
        IsSameOrChild = (Left(normalizedPath, Len(normalizedParent)) = normalizedParent)
    Else
        IsSameOrChild = (Left(normalizedPath, Len(normalizedParent) + 1) = normalizedParent & "\")
    End If
End Function
