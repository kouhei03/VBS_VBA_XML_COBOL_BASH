' ファイル概要: 指定された単一HTTP/HTTPS URLへGETし、ステータスのみ取得します（本文は保存しません）。
' 実行方法: Usage: cscript //nologo 006_HttpStatusProbe.vbs <http(s)-url>
' 実行結果: 単一URLへのHTTP GETとステータス確認。処理結果や状態はコンソールに表示されます。
' 処理解説: HTTP要求を送り、応答コードや応答内容を確認します。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。
Dim url
Dim re
Dim request
' 引数の数を検証し、誤った呼び出しではUsageを表示して終了します。
If WScript.Arguments.Count <> 1 Then
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
    WScript.Echo "Usage: cscript //nologo 006_HttpStatusProbe.vbs <http(s)-url>"
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 正常終了または検証失敗時の終了コードを設定し、呼び出し元へ処理結果を伝えてスクリプトを停止します。
    WScript.Quit 2
End If
url = WScript.Arguments(0)
Set re = New RegExp
re.Pattern = "^https?://[^ ]+$"
re.IgnoreCase = True
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 正常終了または検証失敗時の終了コードを設定し、呼び出し元へ処理結果を伝えてスクリプトを停止します。
If Not re.Test(url) Then WScript.Quit 2
' 処理: 指定された単一URLへHTTP要求を送信します。
Set request = CreateObject("WinHttp.WinHttpRequest.5.1")
request.SetTimeouts 3000, 3000, 5000, 5000
request.Open "GET", url, False
request.Send
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
WScript.Echo "HTTP " & request.Status & " " & request.StatusText
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 正常終了または検証失敗時の終了コードを設定し、呼び出し元へ処理結果を伝えてスクリプトを停止します。
If request.Status < 200 Or request.Status >= 400 Then WScript.Quit 1
