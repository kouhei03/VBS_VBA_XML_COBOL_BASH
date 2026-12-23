' ファイル概要: 標準ハイブファイルのメタデータを確認する（ロード・修復なし）。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo InspectRegistryHiveFiles.vbs
' 実行結果: 標準ハイブファイルのメタデータを確認する（ロード・修復なし）処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim fso
Dim shell
Dim root
Dim hiveName
Dim filePath
Dim file

' =========================
' ファイルシステムオブジェクト初期化ブロック
' =========================
' 詳細設定: CreateObjectでFileSystemObjectを生成し、パス解決、存在確認、読込、書込、コピー、移動、削除を行います。

Set fso = CreateObject("Scripting.FileSystemObject")
Set shell = CreateObject("WScript.Shell")
root = shell.ExpandEnvironmentStrings("%SystemRoot%") & "\System32\Config"
' 処理解説: 標準ハイブのファイル情報を列挙します。ファイル情報だけではハイブの整合性を判定できません。
For Each hiveName In Array("SYSTEM", "SOFTWARE", "SAM", "SECURITY", "DEFAULT")
    filePath = root & "\" & hiveName
    If fso.FileExists(filePath) Then
        Set file = fso.GetFile(filePath)
        WScript.Echo filePath & " size=" & file.Size & " modified=" & file.DateLastModified
    Else
        WScript.Echo "Missing file: " & filePath
    End If
Next
WScript.Echo "File metadata cannot establish hive integrity; no repair was attempted."
