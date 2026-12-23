' ファイル概要: 指定ファイルのバージョン情報を表示します。
' 実行方法: Usage: cscript //nologo 034_ReadFileVersion.vbs <file>
' 実行結果: ファイルバージョン情報表示。処理結果や状態はコンソールに表示されます。
' 処理解説: FileSystemObjectで対象パスを確認し、ファイルやフォルダーを処理します。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim fso
Dim path
' 引数の数を検証し、誤った呼び出しではUsageを表示して終了します。
If WScript.Arguments.Count <> 1 Then
    WScript.Echo "Usage: cscript //nologo 034_ReadFileVersion.vbs <file>"
    WScript.Quit 2
End If
' 処理: ファイルバージョン情報表示。
Set fso = CreateObject("Scripting.FileSystemObject")
path = fso.GetAbsolutePathName(WScript.Arguments(0))
If Not fso.FileExists(path) Then WScript.Quit 2
WScript.Echo "File=" & path
WScript.Echo "FileVersion=" & fso.GetFileVersion(path)
