' ファイル概要: 標準のクラッシュダンプとミニダンプの存在を確認する。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo TestCrashDumpFiles.vbs
' 実行結果: 標準のクラッシュダンプとミニダンプの存在を確認する処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。
Dim fileSystem
Dim shell
Dim windowsPath
Dim dumpPath
Dim miniDumpFolder
Dim folder
Dim fileItem
Dim found
' =========================
' ファイルシステムオブジェクト初期化ブロック
' =========================
' 詳細設定: CreateObjectでFileSystemObjectを生成し、パス解決、存在確認、読込、書込、コピー、移動、削除を行います。
Set fileSystem = CreateObject("Scripting.FileSystemObject")
Set shell = CreateObject("WScript.Shell")
windowsPath = shell.ExpandEnvironmentStrings("%SystemRoot%")

' 処理解説: 標準のMEMORY.DMPとMinidumpフォルダーの存在を確認します。
dumpPath = fileSystem.BuildPath(windowsPath, "MEMORY.DMP")
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
If fileSystem.FileExists(dumpPath) Then
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
    WScript.Echo "Memory dump exists: " & dumpPath
Else
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
    WScript.Echo "No MEMORY.DMP found at the standard path."
End If

miniDumpFolder = fileSystem.BuildPath(windowsPath, "Minidump")
found = False
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
If fileSystem.FolderExists(miniDumpFolder) Then
    Set folder = fileSystem.GetFolder(miniDumpFolder)
' =========================
' コレクション反復ブロック
' =========================
' 詳細設定: 取得したコレクションの各要素を順番に処理し、表示、判定、集計、または出力を行います。
    For Each fileItem In folder.Files
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
        If LCase(fileSystem.GetExtensionName(fileItem.Name)) = "dmp" Then
            found = True
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
            WScript.Echo "Minidump exists: " & fileItem.Path
        End If
    Next
End If
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
If Not found Then WScript.Echo "No minidump files found in the standard folder."
