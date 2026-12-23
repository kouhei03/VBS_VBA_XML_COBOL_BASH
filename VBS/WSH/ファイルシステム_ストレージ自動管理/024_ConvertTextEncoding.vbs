' ファイル概要: BOMを優先判定してテキストをUTF-8へ変換します。BOMなしはsource-charset指定が必要です。
' 実行方法: Usage: cscript //nologo 024_ConvertTextEncoding.vbs <input> <new-output> [source-charset]
' 実行結果: BOM判定または指定文字コードからUTF-8へ変換。処理結果や状態はコンソールに表示されます。
' 処理解説: ADODB.Streamでデータを読み書きし、指定形式の結果を扱います。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。
Dim fso
Dim inputPath
Dim outputPath
Dim fallbackCharset
Dim binary
Dim prefix
Dim sourceCharset
Dim textStream
Dim output
Dim content
' 引数の数を検証し、誤った呼び出しではUsageを表示して終了します。
If WScript.Arguments.Count < 2 Or WScript.Arguments.Count > 3 Then
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
    WScript.Echo "Usage: cscript //nologo 024_ConvertTextEncoding.vbs <input> <new-output> [source-charset]"
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
    WScript.Echo "BOMなしの例: ... input.txt output.txt Shift_JIS"
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 正常終了または検証失敗時の終了コードを設定し、呼び出し元へ処理結果を伝えてスクリプトを停止します。
    WScript.Quit 2
End If
' 処理: BOM判定または指定文字コードからUTF-8へ変換。
Set fso = CreateObject("Scripting.FileSystemObject")
inputPath = fso.GetAbsolutePathName(WScript.Arguments(0))
outputPath = fso.GetAbsolutePathName(WScript.Arguments(1))
fallbackCharset = "Shift_JIS"
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
If WScript.Arguments.Count = 3 Then fallbackCharset = WScript.Arguments(2)
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 正常終了または検証失敗時の終了コードを設定し、呼び出し元へ処理結果を伝えてスクリプトを停止します。
If Not fso.FileExists(inputPath) Or fso.FileExists(outputPath) Then WScript.Quit 2
Set binary = CreateObject("ADODB.Stream")
binary.Type = 1
binary.Open
binary.LoadFromFile inputPath
sourceCharset = fallbackCharset
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
If binary.Size >= 3 Then
    binary.Position = 0
    prefix = binary.Read(3)
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
    If AscB(MidB(prefix, 1, 1)) = 239 And AscB(MidB(prefix, 2, 1)) = 187 And AscB(MidB(prefix, 3, 1)) = 191 Then sourceCharset = "utf-8"
End If
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
If binary.Size >= 2 Then
    binary.Position = 0
    prefix = binary.Read(2)
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
    If AscB(MidB(prefix, 1, 1)) = 255 And AscB(MidB(prefix, 2, 1)) = 254 Then sourceCharset = "unicode"
End If
binary.Close
Set textStream = CreateObject("ADODB.Stream")
textStream.Type = 2
textStream.Charset = sourceCharset
textStream.Open
textStream.LoadFromFile inputPath
textStream.Position = 0
content = textStream.ReadText
textStream.Close
Set textStream = CreateObject("ADODB.Stream")
textStream.Type = 2
textStream.Charset = "utf-8"
textStream.Open
textStream.WriteText content
textStream.SaveToFile outputPath, 1
textStream.Close
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
WScript.Echo "Converted using " & sourceCharset & " -> utf-8: " & outputPath
