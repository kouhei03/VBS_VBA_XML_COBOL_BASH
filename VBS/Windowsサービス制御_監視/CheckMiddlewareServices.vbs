' ファイル概要: SQL ServerとIISのサービス状態を確認する。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo CheckMiddlewareServices.vbs
' 実行結果: SQL ServerとIISのサービス状態を確認する処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: この処理で使用するオブジェクト、引数、集計結果、パス等の型をVBScriptの実行前に明示します。

Dim service
Dim services
Dim item
Dim nameUpper
Dim found

' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続してローカルコンピューターのサービス情報を取得します。変更操作が必要な場合は、対象クラスと権限に注意します。

Set service = GetObject("winmgmts:\\.\root\cimv2")
' 処理解説: WMIの Win32_Service を照会し、Name, DisplayName, State を取得します。
Set services = service.ExecQuery( _
    "SELECT Name, DisplayName, State FROM Win32_Service")
found = False

' =========================
' 照会結果反復ブロック
' =========================
' 詳細設定: 照会またはコレクションで取得した各要素を順番に処理し、表示、判定、集計、またはファイル出力を行います。

For Each item In services
    nameUpper = UCase(item.Name)
    If nameUpper = "W3SVC" Or nameUpper = "WAS" Or _
        nameUpper = "MSSQLSERVER" Or nameUpper = "SQLSERVERAGENT" Or _
        Left(nameUpper, 6) = "MSSQL$" Or Left(nameUpper, 9) = "SQLAGENT$" Then
    found = True
    WScript.Echo item.Name & vbTab & item.DisplayName & vbTab & item.State
End If
Next
If Not found Then WScript.Echo "No matching SQL Server or IIS services found."
