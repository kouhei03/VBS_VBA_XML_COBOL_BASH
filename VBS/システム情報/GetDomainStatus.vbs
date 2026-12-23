' ファイル概要: ドメインまたはワークグループへの参加状態を取得する。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo GetDomainStatus.vbs
' 実行結果: ドメインまたはワークグループへの参加状態を取得する処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim service
Dim systems
Dim system

' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。

Set service = GetObject("winmgmts:\\.\root\cimv2")
' 処理解説: WMIの Win32_ComputerSystem を照会し、PartOfDomain, Domain, Workgroup を取得します。
Set systems = service.ExecQuery( _
    "SELECT PartOfDomain, Domain, Workgroup FROM Win32_ComputerSystem")

For Each system In systems
    If system.PartOfDomain Then
        WScript.Echo "Join type: Domain"
        WScript.Echo "Domain: " & system.Domain
    Else
        WScript.Echo "Join type: Workgroup"
        WScript.Echo "Workgroup: " & system.Workgroup
    End If
Next
