' ファイル概要: 長い処理を想定し、上限付きループでWScript.Sleepを使う例です。
' 実行方法: Usage: cscript //nologo 088_BoundedSleepDemo.vbs <iterations-1..20> <sleep-ms-10..5000>
' 実行結果: 上限付きSleepポーリング例。処理結果や状態はコンソールに表示されます。
' 処理解説: スクリプト引数を使って対象を特定し、検証後に処理します。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。
Dim iterations
Dim intervalMs
Dim i
' 引数の数を検証し、誤った呼び出しではUsageを表示して終了します。
If WScript.Arguments.Count <> 2 Then
    ' 取得した値または処理状態をコンソールへ表示します。
    WScript.Echo "Usage: cscript //nologo 088_BoundedSleepDemo.vbs <iterations-1..20> <sleep-ms-10..5000>"
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 正常終了または検証失敗時の終了コードを設定し、呼び出し元へ処理結果を伝えてスクリプトを停止します。
    WScript.Quit 2
End If
' 処理: 上限付きSleepポーリング例。
If Not IsNumeric(WScript.Arguments(0)) Or Not IsNumeric(WScript.Arguments(1)) Then WScript.Quit 2
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
If CDbl(WScript.Arguments(0)) < 1 Or CDbl(WScript.Arguments(0)) > 20 Or _
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 正常終了または検証失敗時の終了コードを設定し、呼び出し元へ処理結果を伝えてスクリプトを停止します。
    CDbl(WScript.Arguments(1)) < 10 Or CDbl(WScript.Arguments(1)) > 5000 Then WScript.Quit 2
iterations = CLng(WScript.Arguments(0))
intervalMs = CLng(WScript.Arguments(1))
For i = 1 To iterations
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
    WScript.Echo "Sample " & i & " of " & iterations
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
    If i < iterations Then WScript.Sleep intervalMs
Next
