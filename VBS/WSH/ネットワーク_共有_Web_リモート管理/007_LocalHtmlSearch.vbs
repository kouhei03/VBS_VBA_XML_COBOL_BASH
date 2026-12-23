' ファイル概要: ローカルHTMLファイルを検索して一致行番号だけ表示します。Web取得はしません。
' 実行方法: Usage: cscript //nologo 007_LocalHtmlSearch.vbs <local-html-file> <keyword>
' 実行結果: ローカルHTMLファイルのキーワード検索。処理結果や状態はコンソールに表示されます。
' 処理解説: FileSystemObjectで対象パスを確認し、ファイルやフォルダーを処理します。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim fso
Dim path
Dim keyword
Dim file
Dim line
Dim lineNo
Dim matches
' 引数の数を検証し、誤った呼び出しではUsageを表示して終了します。
If WScript.Arguments.Count <> 2 Then
    WScript.Echo "Usage: cscript //nologo 007_LocalHtmlSearch.vbs <local-html-file> <keyword>"
    WScript.Quit 2
End If

' =========================
' ファイルシステムオブジェクト初期化ブロック
' =========================
' 詳細設定: CreateObjectでFileSystemObjectを生成し、パス解決、存在確認、読込、書込、コピー、移動、削除を行います。

Set fso = CreateObject("Scripting.FileSystemObject")
path = fso.GetAbsolutePathName(WScript.Arguments(0))
keyword = WScript.Arguments(1)
If Not fso.FileExists(path) Or keyword = "" Then WScript.Quit 2
' 処理: 入力ファイルを開きます。
Set file = fso.OpenTextFile(path, 1, False, -2)
lineNo = 0
matches = 0
Do Until file.AtEndOfStream
    line = file.ReadLine
    lineNo = lineNo + 1
    If InStr(1, line, keyword, 1) > 0 Then
        WScript.Echo "Match at line " & lineNo
        matches = matches + 1
    End If
Loop
file.Close
WScript.Echo "Matches=" & matches
