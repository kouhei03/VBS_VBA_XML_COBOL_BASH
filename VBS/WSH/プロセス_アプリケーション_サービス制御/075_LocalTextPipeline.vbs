' ファイル概要: 外部ツールを起動せず、テキストを読み込み→キーワード抽出→新規ファイル出力します。
' 実行方法: Usage: cscript //nologo 075_LocalTextPipeline.vbs <input.txt> <new-output.txt> <keyword>
' 実行結果: 外部コマンドを使わないテキスト処理パイプライン。処理結果や状態はコンソールに表示されます。
' 処理解説: FileSystemObjectで対象パスを確認し、ファイルやフォルダーを処理します。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim fso
Dim inputPath
Dim outputPath
Dim keyword
Dim inputFile
Dim outputFile
Dim line
Dim count
' 引数の数を検証し、誤った呼び出しではUsageを表示して終了します。
If WScript.Arguments.Count <> 3 Then
    WScript.Echo "Usage: cscript //nologo 075_LocalTextPipeline.vbs <input.txt> <new-output.txt> <keyword>"
    WScript.Quit 2
End If

' =========================
' ファイルシステムオブジェクト初期化ブロック
' =========================
' 詳細設定: CreateObjectでFileSystemObjectを生成し、パス解決、存在確認、読込、書込、コピー、移動、削除を行います。

Set fso = CreateObject("Scripting.FileSystemObject")
inputPath = fso.GetAbsolutePathName(WScript.Arguments(0))
outputPath = fso.GetAbsolutePathName(WScript.Arguments(1))
keyword = WScript.Arguments(2)
If Not fso.FileExists(inputPath) Or fso.FileExists(outputPath) Or keyword = "" Then WScript.Quit 2
' 処理: 入力ファイルを開きます。
Set inputFile = fso.OpenTextFile(inputPath, 1, False, -2)
Set outputFile = fso.CreateTextFile(outputPath, False, True)
count = 0
Do Until inputFile.AtEndOfStream
    line = inputFile.ReadLine
    If InStr(1, line, keyword, 1) > 0 Then outputFile.WriteLine line: count = count + 1
Loop
inputFile.Close
outputFile.Close
WScript.Echo "Pipeline output lines=" & count & " Path=" & outputPath
