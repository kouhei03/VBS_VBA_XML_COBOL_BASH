' ファイル概要: WMI照会エラー処理の例。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 196_ServiceQueryErrorHandling.vbs
' 実行結果: WMI照会エラー処理の例処理の結果やエラーをコンソールに表示します。

' WMI照会の失敗を明示的に報告する読み取り専用エラーハンドリング例です。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: この処理で使用するオブジェクト、引数、集計結果、パス等の型をVBScriptの実行前に明示します。
Dim service
Dim services
Dim errorNumber
Dim errorDescription
On Error Resume Next
' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続してローカルコンピューターのサービス情報を取得します。変更操作が必要な場合は、対象クラスと権限に注意します。
Set service = GetObject("winmgmts:\\.\root\cimv2")
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 事前条件、ファイルやサービスの存在状態、取得値を判定し、該当時と非該当時の処理を分岐します。
If Err.Number <> 0 Then
    errorNumber = Err.Number
    errorDescription = Err.Description
    On Error GoTo 0
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得情報、エラー内容をコンソールへ整形して出力します。文字列連結時は改行やタブを適切に使います。
    WScript.Echo "WMI connection failed: " & errorNumber & " " & errorDescription
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 処理不能または検証失敗時の終了コードと、呼び出し元へ伝えるメッセージを設定してスクリプトを停止します。
    WScript.Quit 1
End If
' 処理解説: WMIの Win32_Service を照会し、Name を取得します。
Set services = service.ExecQuery("SELECT Name FROM Win32_Service")
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 事前条件、ファイルやサービスの存在状態、取得値を判定し、該当時と非該当時の処理を分岐します。
If Err.Number <> 0 Then
    errorNumber = Err.Number
    errorDescription = Err.Description
    On Error GoTo 0
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得情報、エラー内容をコンソールへ整形して出力します。文字列連結時は改行やタブを適切に使います。
    WScript.Echo "Service query failed: " & errorNumber & " " & errorDescription
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 処理不能または検証失敗時の終了コードと、呼び出し元へ伝えるメッセージを設定してスクリプトを停止します。
    WScript.Quit 1
End If
On Error GoTo 0
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得情報、エラー内容をコンソールへ整形して出力します。文字列連結時は改行やタブを適切に使います。
WScript.Echo "Service query succeeded; count=" & services.Count
