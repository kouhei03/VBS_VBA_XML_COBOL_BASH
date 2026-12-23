' ファイル概要: ローカルコンピューターの共有リソースを一覧表示する。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo ListNetworkShares.vbs
' 実行結果: ローカルコンピューターの共有リソースを一覧表示する処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim service
Dim shares
Dim share

' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。

Set service = GetObject("winmgmts:\\.\root\cimv2")
' 処理解説: WMIの Win32_Share を照会し、Name, Path, Type, Description を取得します。
Set shares = service.ExecQuery( _
    "SELECT Name, Path, Type, Description FROM Win32_Share")

WScript.Echo "Share name" & vbTab & "Path" & vbTab & "Type" & vbTab & "Description"
For Each share In shares
    WScript.Echo share.Name & vbTab & share.Path & vbTab & _
        share.Type & vbTab & share.Description
Next
