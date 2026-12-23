' ファイル概要: バッテリー劣化度算出。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 109_BatteryHealth.vbs
' 実行結果: バッテリー劣化度算出処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。
Dim service
Dim designRows
Dim fullRows
Dim row
Dim designCapacity
Dim fullCapacity
Dim foundDesign
Dim foundFull
' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。
Set service = GetObject("winmgmts:\\.\root\wmi")
' 処理解説: WMIの BatteryStaticData を照会し、DesignedCapacity を取得します。
Set designRows = service.ExecQuery("SELECT DesignedCapacity FROM BatteryStaticData")
' 処理解説: WMIの BatteryFullChargedCapacity を照会し、FullChargedCapacity を取得します。
Set fullRows = service.ExecQuery("SELECT FullChargedCapacity FROM BatteryFullChargedCapacity")
foundDesign = False
foundFull = False
' =========================
' コレクション反復ブロック
' =========================
' 詳細設定: 取得したコレクションの各要素を順番に処理し、表示、判定、集計、または出力を行います。
For Each row In designRows
    designCapacity = CDbl(row.DesignedCapacity)
    foundDesign = True
    Exit For
Next
' =========================
' コレクション反復ブロック
' =========================
' 詳細設定: 取得したコレクションの各要素を順番に処理し、表示、判定、集計、または出力を行います。
For Each row In fullRows
    fullCapacity = CDbl(row.FullChargedCapacity)
    foundFull = True
    Exit For
Next
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
If Not foundDesign Or Not foundFull Or designCapacity <= 0 Then
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
    WScript.Echo "Battery capacity data is unavailable or invalid."
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 正常終了または検証失敗時の終了コードを設定し、呼び出し元へ処理結果を伝えてスクリプトを停止します。
    WScript.Quit 1
End If
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
WScript.Echo "Health percent=" & FormatNumber((fullCapacity / designCapacity) * 100, 2)
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
WScript.Echo "Degradation percent=" & FormatNumber((1 - fullCapacity / designCapacity) * 100, 2)
