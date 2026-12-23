' ファイル概要: プロセスごとのI/O統計を取得する。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo GetProcessIOStats.vbs
' 実行結果: プロセスごとのI/O統計を取得する処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。
Dim service
Dim processes
Dim process
' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。
Set service = GetObject("winmgmts:\\.\root\cimv2")
' 処理解説: WMIの Win32_Process を照会し、Name, ProcessId, ReadOperationCount, WriteOperationCount, ReadTransferCount, WriteTransferCount を取得します。
Set processes = service.ExecQuery( _
    "SELECT Name, ProcessId, ReadOperationCount, WriteOperationCount, " & _
    "ReadTransferCount, WriteTransferCount FROM Win32_Process")

' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
WScript.Echo "Process" & vbTab & "PID" & vbTab & "Read ops" & vbTab & _
    "Write ops" & vbTab & "Read bytes" & vbTab & "Written bytes"
' =========================
' コレクション反復ブロック
' =========================
' 詳細設定: 取得したコレクションの各要素を順番に処理し、表示、判定、集計、または出力を行います。
For Each process In processes
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
    WScript.Echo process.Name & vbTab & process.ProcessId & vbTab & _
        process.ReadOperationCount & vbTab & process.WriteOperationCount & _
        vbTab & process.ReadTransferCount & vbTab & process.WriteTransferCount
Next
