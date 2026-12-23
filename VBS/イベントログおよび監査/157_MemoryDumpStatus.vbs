' ファイル概要: 標準のMEMORY.DMPのメタデータを確認する。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 157_MemoryDumpStatus.vbs
' 実行結果: 標準のMEMORY.DMPのメタデータを確認する処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim shell
Dim fso
Dim systemRoot
Dim dumpPath
Dim dumpFile
Set shell = CreateObject("WScript.Shell")

' =========================
' ファイルシステムオブジェクト初期化ブロック
' =========================
' 詳細設定: CreateObjectでFileSystemObjectを生成し、パス解決、存在確認、読込、書込、コピー、移動、削除を行います。

Set fso = CreateObject("Scripting.FileSystemObject")
systemRoot = shell.ExpandEnvironmentStrings("%SystemRoot%")
' 処理解説: Windowsフォルダーの標準パスだけを確認し、ダンプ内容は開きません。
dumpPath = fso.BuildPath(systemRoot, "MEMORY.DMP")

If fso.FileExists(dumpPath) Then
    Set dumpFile = fso.GetFile(dumpPath)
    WScript.Echo "MEMORY.DMP exists; bytes=" & dumpFile.Size & _
        "; modified=" & dumpFile.DateLastModified
Else
    WScript.Echo "MEMORY.DMP was not found at the standard path."
End If
WScript.Echo "The dump was not opened, copied, or uploaded."
