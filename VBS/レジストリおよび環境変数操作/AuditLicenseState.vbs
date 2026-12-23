' ファイル概要: プロダクトキーを取得せずライセンス状態を確認する。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo AuditLicenseState.vbs
' 実行結果: プロダクトキーを取得せずライセンス状態を確認する処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim service
Dim products
Dim product
Dim licensedCount
Dim statusName

' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。

Set service = GetObject("winmgmts:{impersonationLevel=impersonate}!\\.\root\cimv2")
' 処理解説: WMIの SoftwareLicensingProduct を照会し、Name, LicenseStatus を取得します。
Set products = service.ExecQuery("SELECT Name, LicenseStatus FROM SoftwareLicensingProduct WHERE PartialProductKey IS NOT NULL")
licensedCount = 0
For Each product In products
    Select Case product.LicenseStatus
    Case 0: statusName = "Unlicensed"
    Case 1: statusName = "Licensed"
    Case 2: statusName = "Initial grace"
    Case 3: statusName = "Additional grace"
    Case 4: statusName = "Non-genuine grace"
    Case 5: statusName = "Notification"
    Case 6: statusName = "Extended grace"
    Case Else: statusName = "Unknown"
    End Select
    WScript.Echo product.Name & ": " & statusName
    If product.LicenseStatus = 1 Then licensedCount = licensedCount + 1
Next
If licensedCount = 0 Then WScript.Echo "No licensed product was reported; verify with your organization's licensing tools."
