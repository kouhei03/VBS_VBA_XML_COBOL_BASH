' ファイル概要: ローカルグループを一覧表示する。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo ListLocalGroups.vbs
' 実行結果: ローカルグループを一覧表示する処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim service
Dim groups
Dim group

' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。

Set service = GetObject("winmgmts:\\.\root\cimv2")
' 処理解説: WMIの Win32_Group を照会し、Name, Description を取得します。
Set groups = service.ExecQuery( _
    "SELECT Name, Description FROM Win32_Group WHERE LocalAccount=True")

WScript.Echo "Local group" & vbTab & "Description"
For Each group In groups
    WScript.Echo group.Name & vbTab & group.Description
Next
