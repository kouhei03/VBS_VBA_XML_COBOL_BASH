' ファイル概要: CPUアーキテクチャ詳細。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 052_CpuArchitecture.vbs
' 実行結果: CPUアーキテクチャ詳細処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。
Dim service
Dim processors
Dim processor
Dim architectureName
' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。
Set service = GetObject("winmgmts:\\.\root\cimv2")
' 処理解説: WMIの Win32_Processor を照会し、Architecture, AddressWidth, DataWidth を取得します。
Set processors = service.ExecQuery("SELECT Architecture, AddressWidth, DataWidth FROM Win32_Processor")
' =========================
' コレクション反復ブロック
' =========================
' 詳細設定: 取得したコレクションの各要素を順番に処理し、表示、判定、集計、または出力を行います。
For Each processor In processors
    Select Case processor.Architecture
        Case 0: architectureName = "x86"
        Case 5: architectureName = "ARM"
        Case 9: architectureName = "x64"
        Case 12: architectureName = "ARM64"
        Case 6: architectureName = "Itanium"
        Case Else: architectureName = "Unknown (" & processor.Architecture & ")"
    End Select
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
    WScript.Echo "Architecture=" & architectureName
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
    WScript.Echo "AddressWidth=" & processor.AddressWidth & " DataWidth=" & processor.DataWidth
Next
