' ファイル概要: プリンタードライバー登録の件数を照会します。修復・削除は行いません。
' 実行方法: cscript //nologo 188_PrinterDriverRegistryAudit.vbs
' 実行結果: プリンタードライバー登録の読み取り監査。処理結果や状態はコンソールに表示されます。
' 処理解説: WMIの照会結果を列挙し、条件に一致する情報を処理します。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim service
Dim drivers
Dim driver
Dim count

' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。

Set service = GetObject("winmgmts:\\.\root\cimv2")
' 処理: WMIの照会結果を処理します。
Set drivers = service.ExecQuery("SELECT Name, DriverPath FROM Win32_PrinterDriver")
count = 0
For Each driver In drivers
    count = count + 1
    WScript.Echo "Driver=" & driver.Name & " Path=" & driver.DriverPath
Next
WScript.Echo "Driver registrations=" & count & " (read-only audit)."
