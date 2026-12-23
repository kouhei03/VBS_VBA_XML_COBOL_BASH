' ファイル概要: 指定されたエラー情報の一部の機密値をマスクして表示する。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 165_SanitizedErrorSummary.vbs <number> <source> <description>
'   <>は必須引数、[]は省略可能な引数を示します。値を置き換えて入力してください。
' 実行結果: 指定されたエラー情報の一部の機密値をマスクして表示する処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。
Dim errorNumber
Dim errorSource
Dim errorDescription
Dim integerPattern
' 処理解説: 必要な引数の数が合わない場合、使い方を表示して終了します。
If WScript.Arguments.Count <> 3 Then
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
    WScript.Echo "Usage: cscript //nologo 165_SanitizedErrorSummary.vbs <number> <source> <description>"
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 正常終了または検証失敗時の終了コードを設定し、呼び出し元へ処理結果を伝えてスクリプトを停止します。
    WScript.Quit 2
End If
Set integerPattern = New RegExp
integerPattern.Pattern = "^-?[0-9]{1,10}$"
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
If Not integerPattern.Test(WScript.Arguments(0)) Then
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
    WScript.Echo "Error number must be a signed integer."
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
If CDbl(WScript.Arguments(0)) < -2147483648 Or _
   CDbl(WScript.Arguments(0)) > 2147483647 Then
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
    WScript.Echo "Error number must be an integer in the signed 32-bit range."
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 正常終了または検証失敗時の終了コードを設定し、呼び出し元へ処理結果を伝えてスクリプトを停止します。
    WScript.Quit 2
End If
errorNumber = CLng(WScript.Arguments(0))
errorSource = Left(WScript.Arguments(1), 128)
errorDescription = WScript.Arguments(2)
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
If Len(errorDescription) > 2048 Then errorDescription = Left(errorDescription, 2048)
errorDescription = Redact(errorDescription)

' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
WScript.Echo "Error number: " & errorNumber
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
WScript.Echo "Source: " & Redact(errorSource)
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
WScript.Echo "Sanitized description: " & errorDescription

' =========================
' 関数・プロシージャブロック
' =========================
' 詳細設定: 処理を再利用可能な単位に分離し、引数と戻り値、副作用の範囲を明確にします。
Function Redact(text)
    Dim expression
    Set expression = New RegExp
    expression.Global = True
    expression.IgnoreCase = True
    ' 処理解説: 指定したキー名と区切りに一致する値だけをマスクします。すべての機密情報を検出するものではありません。
    expression.Pattern = "(password|passwd|token|secret|api[_-]?key)\s*[:=]\s*[^;\s,]+"
    Redact = expression.Replace(text, "$1=[REDACTED]")
End Function
