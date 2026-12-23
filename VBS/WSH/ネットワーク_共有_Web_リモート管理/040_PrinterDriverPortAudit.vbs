' ファイル概要: ローカルのプリンタードライバーとポートを一覧表示します。削除はしません。
' 実行方法: cscript //nologo 040_PrinterDriverPortAudit.vbs
' 実行結果: プリンタードライバー・TCPポート一覧。処理結果や状態はコンソールに表示されます。
' 処理解説: WMIの照会結果を列挙し、条件に一致する情報を処理します。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。
Dim service
Dim drivers
Dim driver
Dim ports
Dim port
' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。
Set service = GetObject("winmgmts:\\.\root\cimv2")
' 処理: WMIの照会結果を処理します。
Set drivers = service.ExecQuery("SELECT Name, DriverPath, Version FROM Win32_PrinterDriver")
' =========================
' コレクション反復ブロック
' =========================
' 詳細設定: 取得したコレクションの各要素を順番に処理し、表示、判定、集計、または出力を行います。
For Each driver In drivers
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
    WScript.Echo "Driver=" & driver.Name & " Version=" & driver.Version & " Path=" & driver.DriverPath
Next
' =========================
' WMI照会ブロック
' =========================
' 詳細設定: ExecQueryのWQLに指定した項目だけを取得し、不要な情報や変更操作を行わないよう範囲を限定します。
Set ports = service.ExecQuery("SELECT Name, Description FROM Win32_TCPIPPrinterPort")
' =========================
' コレクション反復ブロック
' =========================
' 詳細設定: 取得したコレクションの各要素を順番に処理し、表示、判定、集計、または出力を行います。
For Each port In ports
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
    WScript.Echo "TCPPort=" & port.Name & " " & port.Description
Next
