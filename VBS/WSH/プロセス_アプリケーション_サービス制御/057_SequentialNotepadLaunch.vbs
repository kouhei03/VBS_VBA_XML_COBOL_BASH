' ファイル概要: 固定アプリNotepadを1～5回、指定間隔を空けて順に起動する例です。
' 実行方法: Usage: cscript //nologo 057_SequentialNotepadLaunch.vbs <count-1..5> <delay-seconds-1..30>
' 実行結果: Notepadの有界な順次起動。処理結果や状態はコンソールに表示されます。
' 処理解説: WScript.Shellを使ってWindowsの設定や状態を照会します。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。
Dim count
Dim delaySeconds
Dim i
Dim shell
' 引数の数を検証し、誤った呼び出しではUsageを表示して終了します。
If WScript.Arguments.Count <> 2 Then
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
    WScript.Echo "Usage: cscript //nologo 057_SequentialNotepadLaunch.vbs <count-1..5> <delay-seconds-1..30>"
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 正常終了または検証失敗時の終了コードを設定し、呼び出し元へ処理結果を伝えてスクリプトを停止します。
    WScript.Quit 2
End If
' 処理: Notepadの有界な順次起動。
If Not IsNumeric(WScript.Arguments(0)) Or Not IsNumeric(WScript.Arguments(1)) Then WScript.Quit 2
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
If CDbl(WScript.Arguments(0)) < 1 Or CDbl(WScript.Arguments(0)) > 5 Or _
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 正常終了または検証失敗時の終了コードを設定し、呼び出し元へ処理結果を伝えてスクリプトを停止します。
    CDbl(WScript.Arguments(1)) < 1 Or CDbl(WScript.Arguments(1)) > 30 Then WScript.Quit 2
count = CLng(WScript.Arguments(0))
delaySeconds = CLng(WScript.Arguments(1))
Set shell = CreateObject("WScript.Shell")
For i = 1 To count
    shell.Run "notepad.exe", 1, False
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
    WScript.Echo "Launched fixed app " & i & " of " & count
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
    If i < count Then WScript.Sleep delaySeconds * 1000
Next
