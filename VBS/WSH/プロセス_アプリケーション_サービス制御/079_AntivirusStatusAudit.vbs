' ファイル概要: SecurityCenter2が公開するウイルス対策製品の状態を照会します。保護機能は変更しません。
' 実行方法: cscript //nologo 079_AntivirusStatusAudit.vbs
' 実行結果: SecurityCenter2の製品状態照会。処理結果や状態はコンソールに表示されます。
' 処理解説: WMIの照会結果を列挙し、条件に一致する情報を処理します。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。
Dim securityCenter
Dim products
Dim product
' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。
Set securityCenter = GetObject("winmgmts:\\.\root\SecurityCenter2")
' 処理: WMIの照会結果を処理します。
Set products = securityCenter.ExecQuery("SELECT displayName, productState, timestamp FROM AntiVirusProduct")
' =========================
' コレクション反復ブロック
' =========================
' 詳細設定: 取得したコレクションの各要素を順番に処理し、表示、判定、集計、または出力を行います。
For Each product In products
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
    WScript.Echo product.displayName & vbTab & "State=" & product.productState & vbTab & "Updated=" & product.timestamp
Next
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
If products.Count = 0 Then WScript.Echo "No products reported by SecurityCenter2."
