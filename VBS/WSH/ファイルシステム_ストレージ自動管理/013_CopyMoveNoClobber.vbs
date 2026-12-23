' ファイル概要: コピー／移動時に同名ファイルを避け、未使用の番号付き名前を選びます。
' 実行方法: Usage: cscript //nologo 013_CopyMoveNoClobber.vbs <file> <destination-folder> <copy|move> [APPLY]
' 実行結果: 衝突を避けるコピー／移動。処理結果や状態はコンソールに表示されます。
' 処理解説: FileSystemObjectで対象パスを確認し、ファイルやフォルダーを処理します。
' 補足: 操作はAPPLY指定時だけ実行します。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。
Dim fso
Dim source
Dim destination
Dim action
Dim mode
Dim file
Dim newPath
Dim i
Dim ext
Dim stem
' 引数の数を検証し、誤った呼び出しではUsageを表示して終了します。
If WScript.Arguments.Count < 3 Or WScript.Arguments.Count > 4 Then
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
    WScript.Echo "Usage: cscript //nologo 013_CopyMoveNoClobber.vbs <file> <destination-folder> <copy|move> [APPLY]"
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
action = LCase(WScript.Arguments(2))
mode = ""
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
If WScript.Arguments.Count = 4 Then mode = UCase(WScript.Arguments(3))
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 正常終了または検証失敗時の終了コードを設定し、呼び出し元へ処理結果を伝えてスクリプトを停止します。
If Not fso.FileExists(source) Or (action <> "copy" And action <> "move") Or (mode <> "" And mode <> "APPLY") Then WScript.Quit 2
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
If Not fso.FolderExists(destination) Then
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
    If mode = "APPLY" Then fso.CreateFolder destination
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
    If mode <> "APPLY" Then WScript.Echo "Destination folder would be created: " & destination
End If
stem = fso.GetBaseName(source)
ext = fso.GetExtensionName(source)
newPath = fso.BuildPath(destination, fso.GetFileName(source))
i = 1
' =========================
' 繰り返し・ポーリングブロック
' =========================
' 詳細設定: 終了条件、待機間隔、最大試行回数、タイムアウト値を確認し、状態変化を安全に監視します。
Do While fso.FileExists(newPath)
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
    If ext = "" Then
        newPath = fso.BuildPath(destination, stem & "_" & i)
    Else
        newPath = fso.BuildPath(destination, stem & "_" & i & "." & ext)
    End If
    i = i + 1
Loop
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
WScript.Echo action & ": " & source & " -> " & newPath
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
If mode = "APPLY" Then
    ' 処理: 対象をコピーします。
    If action = "copy" Then fso.CopyFile source, newPath, False
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
    If action = "move" Then fso.MoveFile source, newPath
Else
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
    WScript.Echo "Preview only; append APPLY to proceed."
End If
