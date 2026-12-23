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
If fileSystem.FileExists(dumpPath) Then
    WScript.Echo "Memory dump exists: " & dumpPath
Else
    WScript.Echo "No MEMORY.DMP found at the standard path."
End If

miniDumpFolder = fileSystem.BuildPath(windowsPath, "Minidump")
found = False
If fileSystem.FolderExists(miniDumpFolder) Then
    Set folder = fileSystem.GetFolder(miniDumpFolder)
    For Each fileItem In folder.Files
        If LCase(fileSystem.GetExtensionName(fileItem.Name)) = "dmp" Then
            found = True
            WScript.Echo "Minidump exists: " & fileItem.Path
        End If
    Next
End If
If Not found Then WScript.Echo "No minidump files found in the standard folder."
