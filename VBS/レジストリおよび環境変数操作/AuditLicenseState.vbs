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
' =========================
' コレクション反復ブロック
' =========================
' 詳細設定: 取得したコレクションの各要素を順番に処理し、表示、判定、集計、または出力を行います。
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
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
    WScript.Echo product.Name & ": " & statusName
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
    If product.LicenseStatus = 1 Then licensedCount = licensedCount + 1
Next
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
If licensedCount = 0 Then WScript.Echo "No licensed product was reported; verify with your organization's licensing tools."
