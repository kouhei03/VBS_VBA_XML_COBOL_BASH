' ファイル概要: SQL ServerとIISのサービス状態を確認する。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo CheckMiddlewareServices.vbs
' 実行結果: SQL ServerとIISのサービス状態を確認する処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim service
Dim services
Dim item
Dim matched
Dim upperName

' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。

Set service = GetObject("winmgmts:\\.\root\cimv2")
' 処理解説: WMIの Win32_Service を照会し、Name, DisplayName, State を取得します。
Set services = service.ExecQuery( _
    "SELECT Name, DisplayName, State FROM Win32_Service")

matched = False
For Each item In services
    upperName = UCase(item.Name)
    If upperName = "W3SVC" Or upperName = "WAS" Or _
        upperName = "MSSQLSERVER" Or upperName = "SQLSERVERAGENT" Or _
        Left(upperName, 6) = "MSSQL$" Or Left(upperName, 9) = "SQLAGENT$" Then
    matched = True
    WScript.Echo item.Name & vbTab & item.DisplayName & vbTab & item.State
End If
Next

If Not matched Then
    WScript.Echo "No matching SQL Server or IIS services were found."
End If
