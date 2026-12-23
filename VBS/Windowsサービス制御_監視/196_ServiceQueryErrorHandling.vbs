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
If Err.Number <> 0 Then
    errorNumber = Err.Number
    errorDescription = Err.Description
    On Error GoTo 0
    WScript.Echo "WMI connection failed: " & errorNumber & " " & errorDescription
    WScript.Quit 1
End If
' 処理解説: WMIの Win32_Service を照会し、Name を取得します。
Set services = service.ExecQuery("SELECT Name FROM Win32_Service")
If Err.Number <> 0 Then
    errorNumber = Err.Number
    errorDescription = Err.Description
    On Error GoTo 0
    WScript.Echo "Service query failed: " & errorNumber & " " & errorDescription
    WScript.Quit 1
End If
On Error GoTo 0
WScript.Echo "Service query succeeded; count=" & services.Count
