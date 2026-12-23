' ファイル概要: シャットダウン操作は実行せず、指定されたカウントダウン条件だけ確認します。
' 実行方法: Usage: cscript //nologo 087_ShutdownPreviewOnly.vbs <requested-delay-seconds>
' 実行結果: シャットダウン条件の確認のみ。処理結果や状態はコンソールに表示されます。
' 処理解説: スクリプト引数を使って対象を特定し、検証後に処理します。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。
Dim seconds
' 引数の数を検証し、誤った呼び出しではUsageを表示して終了します。
If WScript.Arguments.Count <> 1 Then
    ' 取得した値または処理状態をコンソールへ表示します。
    WScript.Echo "Usage: cscript //nologo 087_ShutdownPreviewOnly.vbs <requested-delay-seconds>"
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 正常終了または検証失敗時の終了コードを設定し、呼び出し元へ処理結果を伝えてスクリプトを停止します。
    WScript.Quit 2
End If
' 処理: シャットダウン条件の確認のみ。
If Not IsNumeric(WScript.Arguments(0)) Then WScript.Quit 2
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 正常終了または検証失敗時の終了コードを設定し、呼び出し元へ処理結果を伝えてスクリプトを停止します。
If CDbl(WScript.Arguments(0)) < 0 Or CDbl(WScript.Arguments(0)) > 86400 Then WScript.Quit 2
seconds = CLng(WScript.Arguments(0))
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
WScript.Echo "Preview only: a shutdown countdown of " & seconds & " seconds was requested."
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
WScript.Echo "No shutdown or restart command was issued."
