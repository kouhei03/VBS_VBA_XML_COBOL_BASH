' ファイル概要: 指定テキストを固定のNotepadアプリで開きます。任意コマンドは実行しません。
' 実行方法: Usage: cscript //nologo 053_OpenTextFileInNotepad.vbs <text-file>
' 実行結果: 指定ファイルを固定のNotepadで開く。処理結果や状態はコンソールに表示されます。
' 処理解説: FileSystemObjectで対象パスを確認し、ファイルやフォルダーを処理します。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim fso
Dim path
Dim shell
' 引数の数を検証し、誤った呼び出しではUsageを表示して終了します。
If WScript.Arguments.Count <> 1 Then
    WScript.Echo "Usage: cscript //nologo 053_OpenTextFileInNotepad.vbs <text-file>"
    WScript.Quit 2
End If
' 処理: 指定ファイルを固定のNotepadで開く。
Set fso = CreateObject("Scripting.FileSystemObject")
path = fso.GetAbsolutePathName(WScript.Arguments(0))
If Not fso.FileExists(path) Then
    WScript.Echo "File not found: " & path
    WScript.Quit 1
End If
Set shell = CreateObject("WScript.Shell")
shell.Run "notepad.exe """ & path & """", 1, False
WScript.Echo "Opened in Notepad: " & path
