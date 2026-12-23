' ファイル概要: ローカルコンピューターのドメイン参加状態を表示します。信頼関係の修復はしません。
' 実行方法: cscript //nologo 039_DomainMembershipAudit.vbs
' 実行結果: ローカルのドメイン参加状態確認。処理結果や状態はコンソールに表示されます。
' 処理解説: WMIの照会結果を列挙し、条件に一致する情報を処理します。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim service
Dim systems
Dim item

' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。

Set service = GetObject("winmgmts:\\.\root\cimv2")
' 処理: WMIの照会結果を処理します。
Set systems = service.ExecQuery("SELECT Name, PartOfDomain, Domain FROM Win32_ComputerSystem")
For Each item In systems
    WScript.Echo "Computer=" & item.Name & " PartOfDomain=" & item.PartOfDomain & " Domain=" & item.Domain
Next
WScript.Echo "Read-only membership check; no secure-channel repair was attempted."
