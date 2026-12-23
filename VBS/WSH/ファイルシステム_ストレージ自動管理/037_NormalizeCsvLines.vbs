' ファイル概要: CSVを行単位で読み直し、改行をCRLFに統一して新しいファイルへ出力します。
' 実行方法: Usage: cscript //nologo 037_NormalizeCsvLines.vbs <input.csv> <new-output.csv>
' 実行結果: CSVの末尾空白除去と改行統一。処理結果や状態はコンソールに表示されます。
' 処理解説: FileSystemObjectで対象パスを確認し、ファイルやフォルダーを処理します。
' 補足: 引用符内の改行を含むCSVは対象外です。入力ファイルは変更しません。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim fso
Dim inputPath
Dim outputPath
Dim inputFile
Dim outputFile
Dim line
' 引数の数を検証し、誤った呼び出しではUsageを表示して終了します。
If WScript.Arguments.Count <> 2 Then
    WScript.Echo "Usage: cscript //nologo 037_NormalizeCsvLines.vbs <input.csv> <new-output.csv>"
    WScript.Quit 2
End If

' =========================
' ファイルシステムオブジェクト初期化ブロック
' =========================
' 詳細設定: CreateObjectでFileSystemObjectを生成し、パス解決、存在確認、読込、書込、コピー、移動、削除を行います。

Set fso = CreateObject("Scripting.FileSystemObject")
inputPath = fso.GetAbsolutePathName(WScript.Arguments(0))
outputPath = fso.GetAbsolutePathName(WScript.Arguments(1))
If Not fso.FileExists(inputPath) Or fso.FileExists(outputPath) Then WScript.Quit 2
' 処理: 入力ファイルを開きます。
Set inputFile = fso.OpenTextFile(inputPath, 1, False, -2)
Set outputFile = fso.CreateTextFile(outputPath, False, True)
Do Until inputFile.AtEndOfStream
    line = inputFile.ReadLine
    outputFile.WriteLine TrimRight(line)
Loop
inputFile.Close
outputFile.Close
WScript.Echo "Normalized line endings: " & outputPath

Function TrimRight(value)
    Dim re
    Set re = New RegExp
    re.Pattern = "[ \t]+$"
    TrimRight = re.Replace(value, "")
End Function
