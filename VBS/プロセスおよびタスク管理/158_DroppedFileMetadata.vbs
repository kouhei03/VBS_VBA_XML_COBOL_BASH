' ファイル概要: ドロップファイルのメタデータ取得。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 158_DroppedFileMetadata.vbs <ファイルパス> [ファイルパス ...]
'   <>は必須引数、[]は省略可能な引数を示します。値を置き換えて入力してください。
' 実行結果: ドロップファイルのメタデータ取得処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。
Dim fso
Dim i
Dim path
Dim file
' =========================
' ファイルシステムオブジェクト初期化ブロック
' =========================
' 詳細設定: CreateObjectでFileSystemObjectを生成し、パス解決、存在確認、読込、書込、コピー、移動、削除を行います。
Set fso=CreateObject("Scripting.FileSystemObject")
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 正常終了または検証失敗時の終了コードを設定し、呼び出し元へ処理結果を伝えてスクリプトを停止します。
If WScript.Arguments.Count=0 Then WScript.Echo "Drop one or more files onto the script or pass file paths.": WScript.Quit 2
' 処理解説: 各引数をファイルパスとして確認し、存在するファイルのメタデータを表示します。
For i=0 To WScript.Arguments.Count-1
    path=WScript.Arguments(i)
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
    If fso.FileExists(path) Then
        Set file=fso.GetFile(path)
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
        WScript.Echo file.Path & " bytes=" & file.Size & " modified=" & file.DateLastModified
    Else
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
        WScript.Echo "Not a file: " & path
    End If
Next
