' ファイル概要: Hyper-V仮想マシン名と電源状態を読み取ります。状態変更は行いません。
' 実行方法: cscript //nologo 081_HyperVGuestStateAudit.vbs
' 実行結果: Hyper-V仮想マシン状態照会（制御なし）。処理結果や状態はコンソールに表示されます。
' 処理解説: WMIの照会結果を列挙し、条件に一致する情報を処理します。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim virtualization
Dim machines
Dim machine

' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。

Set virtualization = GetObject("winmgmts:\\.\root\virtualization\v2")
' 処理: WMIの照会結果を処理します。
Set machines = virtualization.ExecQuery("SELECT ElementName, EnabledState, HealthState FROM Msvm_ComputerSystem WHERE Caption='Virtual Machine'")
For Each machine In machines
    WScript.Echo machine.ElementName & vbTab & "EnabledState=" & machine.EnabledState & vbTab & "HealthState=" & machine.HealthState
Next
