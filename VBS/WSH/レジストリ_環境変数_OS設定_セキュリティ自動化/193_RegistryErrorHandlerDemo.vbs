' ファイル概要: 固定のデモ値を読み、存在しない場合とアクセスエラーを明示して処理します。
' 実行方法: cscript //nologo 193_RegistryErrorHandlerDemo.vbs
' 実行結果: レジストリ読取エラー処理デモ。処理結果や状態はコンソールに表示されます。
' 処理解説: レジストリ値を読み取り、値または読み取りエラーを表示します。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。
Dim shell
Dim path
Dim value
Dim errorNumber
Dim errorText
Set shell = CreateObject("WScript.Shell")
path = "HKEY_CURRENT_USER\Software\WSH\SafeExamples\ErrorDemo"
On Error Resume Next
' 処理: 対象のレジストリ値を読み取ります。
value = shell.RegRead(path)
errorNumber = Err.Number
errorText = Err.Description
Err.Clear
On Error GoTo 0
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
If errorNumber = 0 Then
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
    WScript.Echo "Value=" & value
ElseIf errorNumber = 1 Or errorNumber = -2147024894 Then
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
    WScript.Echo "Demo value is absent."
Else
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
    WScript.Echo "Registry read failed. Error=" & errorNumber & " " & errorText
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 正常終了または検証失敗時の終了コードを設定し、呼び出し元へ処理結果を伝えてスクリプトを停止します。
    WScript.Quit 1
End If
