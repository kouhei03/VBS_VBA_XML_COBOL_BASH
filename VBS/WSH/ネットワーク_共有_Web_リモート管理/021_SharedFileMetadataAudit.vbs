' ファイル概要: 指定した単一共有ファイルの更新日時・サイズ・ACL所有者情報を照会します。
' 実行方法: Usage: cscript //nologo 021_SharedFileMetadataAudit.vbs <file-path>
' 実行結果: 単一共有ファイルのメタデータとACL確認。処理結果や状態はコンソールに表示されます。
' 処理解説: 外部コマンドの標準出力・標準エラーを読み取って結果を処理します。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim path
Dim re
Dim fso
Dim file
Dim shell
Dim runner
Dim line
' 引数の数を検証し、誤った呼び出しではUsageを表示して終了します。
If WScript.Arguments.Count <> 1 Then
    WScript.Echo "Usage: cscript //nologo 021_SharedFileMetadataAudit.vbs <file-path>"
    WScript.Quit 2
End If
path = WScript.Arguments(0)
Set re = New RegExp
re.Pattern = "^(?:[A-Za-z]:\\|\\\\)[A-Za-z0-9 _.$-][A-Za-z0-9 _.$\\-]*$"
If Not re.Test(path) Then WScript.Quit 2

' =========================
' ファイルシステムオブジェクト初期化ブロック
' =========================
' 詳細設定: CreateObjectでFileSystemObjectを生成し、パス解決、存在確認、読込、書込、コピー、移動、削除を行います。

Set fso = CreateObject("Scripting.FileSystemObject")
If Not fso.FileExists(path) Then WScript.Quit 1
Set file = fso.GetFile(path)
WScript.Echo "Path=" & file.Path & " Bytes=" & file.Size & " Modified=" & file.DateLastModified
Set shell = CreateObject("WScript.Shell")
' 処理: 外部コマンドの出力を読み取ります。
Set runner = shell.Exec("icacls.exe """ & path & """")
Do While Not runner.StdOut.AtEndOfStream
    line = runner.StdOut.ReadLine
    WScript.Echo line
Loop
If runner.ExitCode <> 0 Then WScript.Quit runner.ExitCode
WScript.Echo "ACL output may show permissions, not the last user who modified the file."
