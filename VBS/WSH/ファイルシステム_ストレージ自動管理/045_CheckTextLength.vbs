' ファイル概要: テキストの文字数を調べ、最小文字数未満ならエラー終了します。
' 実行方法: Usage: cscript //nologo 045_CheckTextLength.vbs <text-file> <minimum-characters>
' 実行結果: テキスト文字数と最小値の検証。処理結果や状態はコンソールに表示されます。
' 処理解説: FileSystemObjectで対象パスを確認し、ファイルやフォルダーを処理します。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim fso
Dim path
Dim minimum
Dim file
Dim content
' 引数の数を検証し、誤った呼び出しではUsageを表示して終了します。
If WScript.Arguments.Count <> 2 Then
    WScript.Echo "Usage: cscript //nologo 045_CheckTextLength.vbs <text-file> <minimum-characters>"
    WScript.Quit 2
End If
If Not IsNumeric(WScript.Arguments(1)) Then
    WScript.Echo "Minimum character count must be numeric."
    WScript.Quit 2
End If

' =========================
' ファイルシステムオブジェクト初期化ブロック
' =========================
' 詳細設定: CreateObjectでFileSystemObjectを生成し、パス解決、存在確認、読込、書込、コピー、移動、削除を行います。

Set fso = CreateObject("Scripting.FileSystemObject")
path = fso.GetAbsolutePathName(WScript.Arguments(0))
If Not fso.FileExists(path) Or CDbl(WScript.Arguments(1)) < 0 Or CDbl(WScript.Arguments(1)) > 2147483647 Then WScript.Quit 2
minimum = CLng(WScript.Arguments(1))
' 処理: 入力ファイルを開きます。
Set file = fso.OpenTextFile(path, 1, False, -2)
content = file.ReadAll
file.Close
WScript.Echo "Characters=" & Len(content) & " Minimum=" & minimum
If Len(content) < minimum Then
    WScript.Echo "ERROR: text is shorter than required."
    WScript.Quit 1
End If
