' ファイル概要: 画像ヘッダーを確認し、JPEG/PNG/GIF/BMPの拡張子を正規化します。
' 実行方法: Usage: cscript //nologo 028_NormalizeImageExtensions.vbs <folder> [APPLY]
' 実行結果: 画像ヘッダーに基づく拡張子正規化。処理結果や状態はコンソールに表示されます。
' 処理解説: ADODB.Streamでデータを読み書きし、指定形式の結果を扱います。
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
Dim stream
Dim data
Dim kind
Dim extension
Dim target
' 引数の数を検証し、誤った呼び出しではUsageを表示して終了します。
If WScript.Arguments.Count < 1 Or WScript.Arguments.Count > 2 Then
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
    WScript.Echo "Usage: cscript //nologo 028_NormalizeImageExtensions.vbs <folder> [APPLY]"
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
Set folder = fso.GetFolder(root)
' 処理: 対象の一覧を1件ずつ処理します。
For Each file In folder.Files
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 1
    stream.Open
    stream.LoadFromFile file.Path
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
    If stream.Size >= 8 Then
        stream.Position = 0
        data = stream.Read(8)
        kind = ""
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
        If AscB(MidB(data, 1, 1)) = 255 And AscB(MidB(data, 2, 1)) = 216 Then kind = "jpg"
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
        If AscB(MidB(data, 1, 1)) = 137 And MidB(data, 2, 3) = "PNG" Then kind = "png"
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
        If MidB(data, 1, 3) = "GIF" Then kind = "gif"
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
        If AscB(MidB(data, 1, 1)) = 66 And AscB(MidB(data, 2, 1)) = 77 Then kind = "bmp"
        stream.Close
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
        If kind <> "" And LCase(fso.GetExtensionName(file.Name)) <> kind Then
            extension = fso.GetExtensionName(file.Name)
            target = fso.BuildPath(root, fso.GetBaseName(file.Name) & "." & kind)
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
            If Not fso.FileExists(target) Then
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
                WScript.Echo file.Name & " -> " & fso.GetFileName(target)
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
                If mode = "APPLY" Then file.Name = fso.GetFileName(target)
            Else
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
                WScript.Echo "Skipped collision: " & target
            End If
        End If
    Else
        stream.Close
    End If
Next
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
If mode <> "APPLY" Then WScript.Echo "Preview only; append APPLY to rename."
