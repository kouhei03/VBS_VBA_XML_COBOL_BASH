' ファイル概要: ごみ箱の内容と件数を表示します。完全削除は確認語を指定した場合だけ実行します。
' 実行方法: Usage: cscript //nologo 029_EmptyRecycleBin.vbs [EMPTY-RECYCLE-BIN]
' 実行結果: ごみ箱の内容表示／確認語指定時の削除要求。処理結果や状態はコンソールに表示されます。
' 処理解説: スクリプト引数を使って対象を特定し、検証後に処理します。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。
Dim shell
Dim recycleBin
Dim items
Dim item
Dim confirm
Dim count
confirm = ""
' 引数の数を検証し、誤った呼び出しではUsageを表示して終了します。
If WScript.Arguments.Count > 1 Then
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
    WScript.Echo "Usage: cscript //nologo 029_EmptyRecycleBin.vbs [EMPTY-RECYCLE-BIN]"
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 正常終了または検証失敗時の終了コードを設定し、呼び出し元へ処理結果を伝えてスクリプトを停止します。
    WScript.Quit 2
End If
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
If WScript.Arguments.Count = 1 Then confirm = UCase(WScript.Arguments(0))
Set shell = CreateObject("Shell.Application")
Set recycleBin = shell.Namespace(10)
Set items = recycleBin.Items
count = items.Count
' 処理: 対象の一覧を1件ずつ処理します。
For Each item In items
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
    WScript.Echo item.Name
Next
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
WScript.Echo "Items=" & count
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
If confirm = "EMPTY-RECYCLE-BIN" Then
    items.InvokeVerb "delete"
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
    WScript.Echo "Delete requested; Windows may still display a confirmation dialog."
Else
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
    WScript.Echo "Preview only; pass EMPTY-RECYCLE-BIN to request deletion."
End If
