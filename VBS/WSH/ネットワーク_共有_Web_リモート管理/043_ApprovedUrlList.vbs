' ファイル概要: 管理者が指定したURLを一覧表示します。ブラウザ起動や一斉アクセスはしません。
' 実行方法: Usage: cscript //nologo 043_ApprovedUrlList.vbs <urls.txt>
' 実行結果: URLリストの検証・表示（ブラウザー起動なし）。処理結果や状態はコンソールに表示されます。
' 処理解説: FileSystemObjectで対象パスを確認し、ファイルやフォルダーを処理します。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim fso
Dim path
Dim file
Dim line
Dim re
' 引数の数を検証し、誤った呼び出しではUsageを表示して終了します。
If WScript.Arguments.Count <> 1 Then
    WScript.Echo "Usage: cscript //nologo 043_ApprovedUrlList.vbs <urls.txt>"
    WScript.Quit 2
End If

' =========================
' ファイルシステムオブジェクト初期化ブロック
' =========================
' 詳細設定: CreateObjectでFileSystemObjectを生成し、パス解決、存在確認、読込、書込、コピー、移動、削除を行います。

Set fso = CreateObject("Scripting.FileSystemObject")
path = fso.GetAbsolutePathName(WScript.Arguments(0))
If Not fso.FileExists(path) Then WScript.Quit 2
Set re = New RegExp
re.Pattern = "^https?://[^ ]+$"
re.IgnoreCase = True
' 処理: 入力ファイルを開きます。
Set file = fso.OpenTextFile(path, 1, False, -2)
Do Until file.AtEndOfStream
    line = Trim(file.ReadLine)
    If line <> "" Then
        If Not re.Test(line) Then
            file.Close
            WScript.Echo "Invalid URL entry."
            WScript.Quit 1
        End If
        WScript.Echo line
    End If
Loop
file.Close
WScript.Echo "URLs listed only; none were opened."
