' ファイル概要: 単純な1行1レコードCSV向け。引用符内のカンマ／改行を含むCSVは対象外です。
' 実行方法: Usage: cscript //nologo 006_FilterCsvColumn.vbs <input.csv> <output.csv> <1-based-column> <value>
' 実行結果: 指定列の値によるCSV行抽出。処理結果や状態はコンソールに表示されます。
' 処理解説: FileSystemObjectで対象パスを確認し、ファイルやフォルダーを処理します。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim fso
Dim inputPath
Dim outputPath
Dim columnNo
Dim expected
Dim inputFile
Dim outputFile
Dim line
Dim fields
Dim rowNo
' 引数の数を検証し、誤った呼び出しではUsageを表示して終了します。
If WScript.Arguments.Count <> 4 Then
    WScript.Echo "Usage: cscript //nologo 006_FilterCsvColumn.vbs <input.csv> <output.csv> <1-based-column> <value>"
    WScript.Quit 2
End If

' =========================
' ファイルシステムオブジェクト初期化ブロック
' =========================
' 詳細設定: CreateObjectでFileSystemObjectを生成し、パス解決、存在確認、読込、書込、コピー、移動、削除を行います。

Set fso = CreateObject("Scripting.FileSystemObject")
inputPath = fso.GetAbsolutePathName(WScript.Arguments(0))
outputPath = fso.GetAbsolutePathName(WScript.Arguments(1))
If Not fso.FileExists(inputPath) Or fso.FileExists(outputPath) Or Not IsNumeric(WScript.Arguments(2)) Then WScript.Quit 2
columnNo = CLng(WScript.Arguments(2))
If columnNo < 1 Then WScript.Quit 2
expected = WScript.Arguments(3)
' 処理: 入力ファイルを開きます。
Set inputFile = fso.OpenTextFile(inputPath, 1, False, -2)
Set outputFile = fso.CreateTextFile(outputPath, False, True)
rowNo = 0
Do Until inputFile.AtEndOfStream
    line = inputFile.ReadLine
    fields = Split(line, ",")
    If rowNo = 0 Then
        If columnNo > UBound(fields) + 1 Then
            inputFile.Close
            outputFile.Close
            ' 処理: 条件に一致した対象を削除します。
            fso.DeleteFile outputPath, True
            WScript.Echo "Column is outside the header."
            WScript.Quit 2
        End If
        outputFile.WriteLine line
    ElseIf columnNo <= UBound(fields) + 1 Then
        If Trim(fields(columnNo - 1)) = expected Then outputFile.WriteLine line
    End If
    rowNo = rowNo + 1
Loop
inputFile.Close
outputFile.Close
WScript.Echo "Wrote " & outputPath
