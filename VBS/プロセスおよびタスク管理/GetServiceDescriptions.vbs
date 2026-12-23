' ファイル概要: サービスの表示名と説明を取得する。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo GetServiceDescriptions.vbs
' 実行結果: サービスの表示名と説明を取得する処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim service
Dim services
Dim item
Dim description

' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。

Set service = GetObject("winmgmts:\\.\root\cimv2")
' 処理解説: WMIの Win32_Service を照会し、Name, DisplayName, Description を取得します。
Set services = service.ExecQuery( _
    "SELECT Name, DisplayName, Description FROM Win32_Service")

WScript.Echo "Service name" & vbTab & "Display name" & vbTab & "Description"
For Each item In services
    description = item.Description
    If IsNull(description) Then
        description = "(no description)"
    ElseIf Len(description) = 0 Then
        description = "(no description)"
    End If
    WScript.Echo item.Name & vbTab & item.DisplayName & vbTab & description
Next
