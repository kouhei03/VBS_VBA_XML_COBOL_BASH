' ファイル概要: 指定フォルダー直下のファイルを名前順に連番化します。衝突確認後、APPLYで実行します。
' 実行方法: Usage: cscript //nologo 017_NumberFiles.vbs <folder> [APPLY]
' 実行結果: 名前順の連番リネーム。処理結果や状態はコンソールに表示されます。
' 処理解説: FileSystemObjectで対象パスを確認し、ファイルやフォルダーを処理します。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。
Dim fso
Dim root
Dim mode
Dim folder
Dim file
Dim names()
Dim tempNames()
Dim tempSet
Dim count
Dim i
Dim j
Dim swap
Dim target
Dim stem
Dim width
Dim tempPath
' 引数の数を検証し、誤った呼び出しではUsageを表示して終了します。
If WScript.Arguments.Count < 1 Or WScript.Arguments.Count > 2 Then
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
    WScript.Echo "Usage: cscript //nologo 017_NumberFiles.vbs <folder> [APPLY]"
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
root = fso.GetAbsolutePathName(WScript.Arguments(0))
mode = ""
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
If WScript.Arguments.Count = 2 Then mode = UCase(WScript.Arguments(1))
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 正常終了または検証失敗時の終了コードを設定し、呼び出し元へ処理結果を伝えてスクリプトを停止します。
If Not fso.FolderExists(root) Or (mode <> "" And mode <> "APPLY") Then WScript.Quit 2
count = 0
' 処理: 対象の一覧を1件ずつ処理します。
For Each file In fso.GetFolder(root).Files
    ReDim Preserve names(count)
    names(count) = file.Path
    count = count + 1
Next
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
If count = 0 Then
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
    WScript.Echo "No files to number."
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 正常終了または検証失敗時の終了コードを設定し、呼び出し元へ処理結果を伝えてスクリプトを停止します。
    WScript.Quit 0
End If
For i = 0 To count - 2
    For j = i + 1 To count - 1
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
        If StrComp(fso.GetFileName(names(i)), fso.GetFileName(names(j)), 1) > 0 Then
            swap = names(i): names(i) = names(j): names(j) = swap
        End If
    Next
Next
width = Len(CStr(count))
For i = 0 To count - 1
    Set file = fso.GetFile(names(i))
    stem = Right(String(width, "0") & CStr(i + 1), width) & "_" & file.Name
    target = fso.BuildPath(root, stem)
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
    If fso.FileExists(target) Then
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
        WScript.Echo "Name collision: " & target
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 正常終了または検証失敗時の終了コードを設定し、呼び出し元へ処理結果を伝えてスクリプトを停止します。
        WScript.Quit 1
    End If
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
    WScript.Echo file.Name & " -> " & stem
Next
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
If mode <> "APPLY" Then
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
    WScript.Echo "Preview only; append APPLY to rename."
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 正常終了または検証失敗時の終了コードを設定し、呼び出し元へ処理結果を伝えてスクリプトを停止します。
    WScript.Quit 0
End If
' 一時名を経由して、元ファイル名との衝突を避けます。
ReDim tempNames(count - 1)
Set tempSet = CreateObject("Scripting.Dictionary")
tempSet.CompareMode = 1
For i = 0 To count - 1
    Do
        tempNames(i) = fso.GetTempName
        tempPath = fso.BuildPath(root, tempNames(i))
    Loop While fso.FileExists(tempPath) Or tempSet.Exists(tempNames(i))
    tempSet.Add tempNames(i), True
Next
For i = 0 To count - 1
    Set file = fso.GetFile(names(i))
    file.Name = tempNames(i)
Next
For i = 0 To count - 1
    Set file = fso.GetFile(fso.BuildPath(root, tempNames(i)))
    file.Name = Right(String(width, "0") & CStr(i + 1), width) & "_" & fso.GetFileName(names(i))
Next
