' ファイル概要: ShellのZIP機能でフォルダーを圧縮します。既存のZIPは上書きしません。
' 実行方法: Usage: cscript //nologo 018_ZipFolder.vbs <folder> <new-archive.zip>
' 実行結果: Windows Shellによる新規ZIP作成。処理結果や状態はコンソールに表示されます。
' 処理解説: ADODB.Streamでデータを読み書きし、指定形式の結果を扱います。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。
Dim fso
Dim source
Dim zipPath
Dim stream
Dim shell
Dim zipFolder
Dim sourceFolder
Dim deadline
Dim lastSize
Dim stableSince
Dim currentSize
' 引数の数を検証し、誤った呼び出しではUsageを表示して終了します。
If WScript.Arguments.Count <> 2 Then
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
    WScript.Echo "Usage: cscript //nologo 018_ZipFolder.vbs <folder> <new-archive.zip>"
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
zipPath = fso.GetAbsolutePathName(WScript.Arguments(1))
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
If Not fso.FolderExists(source) Or LCase(fso.GetExtensionName(zipPath)) <> "zip" Or _
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 正常終了または検証失敗時の終了コードを設定し、呼び出し元へ処理結果を伝えてスクリプトを停止します。
    fso.FileExists(zipPath) Or fso.FolderExists(zipPath) Or Not fso.FolderExists(fso.GetParentFolderName(zipPath)) Then WScript.Quit 2
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
If IsSameOrChild(zipPath, source) Then
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
    WScript.Echo "Archive must be outside the source folder."
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 正常終了または検証失敗時の終了コードを設定し、呼び出し元へ処理結果を伝えてスクリプトを停止します。
    WScript.Quit 2
End If
Set stream = CreateObject("ADODB.Stream")
stream.Type = 2
stream.Charset = "windows-1252"
stream.Open
stream.WriteText Chr(80) & Chr(75) & Chr(5) & Chr(6) & String(18, Chr(0))
stream.SaveToFile zipPath, 1
stream.Close
Set shell = CreateObject("Shell.Application")
Set zipFolder = shell.NameSpace(zipPath)
Set sourceFolder = shell.NameSpace(source)
zipFolder.CopyHere sourceFolder.Items, 20
deadline = DateAdd("n", 10, Now)
lastSize = -1
stableSince = Now
' 処理: 条件を確認しながら処理を繰り返します。
Do While Now < deadline
    currentSize = fso.GetFile(zipPath).Size
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
    If currentSize <> lastSize Then
        lastSize = currentSize
        stableSince = Now
    ElseIf zipFolder.Items.Count >= sourceFolder.Items.Count And DateDiff("s", stableSince, Now) >= 5 Then
        Exit Do
    End If
    WScript.Sleep 1000
Loop
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
If Now >= deadline Or zipFolder.Items.Count < sourceFolder.Items.Count Then
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
    WScript.Echo "Archive operation timed out; inspect " & zipPath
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
WScript.Echo "Created: " & zipPath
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
