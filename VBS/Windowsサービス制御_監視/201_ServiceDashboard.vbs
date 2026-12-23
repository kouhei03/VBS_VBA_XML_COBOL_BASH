' ファイル概要: 新規HTMLサービスダッシュボード。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 201_ServiceDashboard.vbs <new-html-path>
'   <>は必須引数、[]は省略可能な引数を示します。値を置き換えて入力してください。
' 実行結果: サービス状態のHTMLダッシュボードを新規作成し、処理結果を表示します。

' ローカルサービス状態のHTMLダッシュボードを新規作成します。既存ファイルは上書きしません。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: この処理で使用するオブジェクト、引数、集計結果、パス等の型をVBScriptの実行前に明示します。
Dim fso
Dim path
Dim file
Dim service
Dim services
Dim item
' 処理解説: 必要な引数の数が合わない場合、使い方を表示して終了します。
If WScript.Arguments.Count <> 1 Then
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得情報、エラー内容をコンソールへ整形して出力します。文字列連結時は改行やタブを適切に使います。
    WScript.Echo "Usage: cscript //nologo 201_ServiceDashboard.vbs <new-html-path>"
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 処理不能または検証失敗時の終了コードと、呼び出し元へ伝えるメッセージを設定してスクリプトを停止します。
    WScript.Quit 2
End If
path = WScript.Arguments(0)
' =========================
' ファイルシステムオブジェクト初期化ブロック
' =========================
' 詳細設定: CreateObjectでFileSystemObjectを生成し、存在確認、パス解決、読み書き、コピー、移動、削除を行います。
Set fso = CreateObject("Scripting.FileSystemObject")
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 事前条件、ファイルやサービスの存在状態、取得値を判定し、該当時と非該当時の処理を分岐します。
If fso.FileExists(path) Then
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得情報、エラー内容をコンソールへ整形して出力します。文字列連結時は改行やタブを適切に使います。
    WScript.Echo "Refusing to overwrite: " & path
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 処理不能または検証失敗時の終了コードと、呼び出し元へ伝えるメッセージを設定してスクリプトを停止します。
    WScript.Quit 2
End If
' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続してローカルコンピューターのサービス情報を取得します。変更操作が必要な場合は、対象クラスと権限に注意します。
Set service = GetObject("winmgmts:\\.\root\cimv2")
' 処理解説: WMIの Win32_Service を照会し、Name, DisplayName, State, StartMode を取得します。
Set services = service.ExecQuery("SELECT Name, DisplayName, State, StartMode FROM Win32_Service")
' 処理解説: 上書き引数をFalseにして、新しい出力ファイルのみを作成します。
Set file = fso.CreateTextFile(path, False, True)
file.WriteLine "<!doctype html><html><head><meta charset=""utf-8""><title>Service report</title></head><body><h1>Service dashboard</h1><table><tr><th>Name</th><th>Display name</th><th>State</th><th>Start mode</th></tr>"
' =========================
' 照会結果反復ブロック
' =========================
' 詳細設定: 照会またはコレクションで取得した各要素を順番に処理し、表示、判定、集計、またはファイル出力を行います。
For Each item In services
    file.WriteLine "<tr><td>" & Html(item.Name) & "</td><td>" & Html(item.DisplayName) & "</td><td>" & Html(item.State) & "</td><td>" & Html(item.StartMode) & "</td></tr>"
Next
file.WriteLine "</table></body></html>"
file.Close
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得情報、エラー内容をコンソールへ整形して出力します。文字列連結時は改行やタブを適切に使います。
WScript.Echo "Report written: " & path
' 処理解説: 値中のHTML特殊文字をエスケープして、データがタグとして解釈されるのを防ぎます。
Function Html(value)
    Dim text
    text = CStr(value)
    text = Replace(text, "&", "&amp;")
    text = Replace(text, "<", "&lt;")
    text = Replace(text, ">", "&gt;")
    text = Replace(text, Chr(34), "&quot;")
    Html = text
End Function
