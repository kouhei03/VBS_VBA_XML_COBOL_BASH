' ファイル概要: ミニダンプのメタデータを列挙する（移動・コピーなし）。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 158_MiniDumpInventory.vbs
' 実行結果: ミニダンプのメタデータを列挙する（移動・コピーなし）処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。
Dim fso
Dim shell
Dim folderPath
Dim folder
Dim fileItem
Dim count
Dim totalBytes
' =========================
' ファイルシステムオブジェクト初期化ブロック
' =========================
' 詳細設定: CreateObjectでFileSystemObjectを生成し、パス解決、存在確認、読込、書込、コピー、移動、削除を行います。
Set fso = CreateObject("Scripting.FileSystemObject")
Set shell = CreateObject("WScript.Shell")
folderPath = fso.BuildPath(shell.ExpandEnvironmentStrings("%SystemRoot%"), "Minidump")
count = 0
totalBytes = 0

' 処理解説: 標準フォルダーのDMPファイルを対象に、件数とサイズを集計します。
If fso.FolderExists(folderPath) Then
    Set folder = fso.GetFolder(folderPath)
' =========================
' コレクション反復ブロック
' =========================
' 詳細設定: 取得したコレクションの各要素を順番に処理し、表示、判定、集計、または出力を行います。
    For Each fileItem In folder.Files
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
        If LCase(fso.GetExtensionName(fileItem.Name)) = "dmp" Then
            count = count + 1
            totalBytes = totalBytes + fileItem.Size
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
            WScript.Echo fileItem.Name & vbTab & fileItem.Size & vbTab & fileItem.DateLastModified
        End If
    Next
Else
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
    WScript.Echo "Standard minidump folder is unavailable."
End If
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
WScript.Echo "Minidump count: " & count & "; total bytes: " & totalBytes
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
WScript.Echo "Files were not moved or copied."
