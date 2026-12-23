' ファイル概要: 親子プロセス関係のツリー表示。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 085_ProcessTree.vbs
' 実行結果: 親子プロセス関係のツリー表示処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。
Dim service
Dim records
Dim process
Dim names
Dim parents
Dim pid
Dim parentPid
Dim chain
Dim depth
' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。
Set service = GetObject("winmgmts:\\.\root\cimv2")
' 処理解説: WMIの Win32_Process を照会し、Name,ProcessId,ParentProcessId を取得します。
Set records = service.ExecQuery("SELECT Name,ProcessId,ParentProcessId FROM Win32_Process")
Set names = CreateObject("Scripting.Dictionary")
Set parents = CreateObject("Scripting.Dictionary")
' =========================
' コレクション反復ブロック
' =========================
' 詳細設定: 取得したコレクションの各要素を順番に処理し、表示、判定、集計、または出力を行います。
For Each process In records
    names(CStr(process.ProcessId)) = process.Name
    parents(CStr(process.ProcessId)) = CStr(process.ParentProcessId)
Next
' =========================
' コレクション反復ブロック
' =========================
' 詳細設定: 取得したコレクションの各要素を順番に処理し、表示、判定、集計、または出力を行います。
For Each process In records
    pid = CStr(process.ProcessId)
    parentPid = parents(pid)
    chain = process.Name & " (PID " & pid & ")"
    depth = 0
' =========================
' 繰り返し・ポーリングブロック
' =========================
' 詳細設定: 終了条件、待機間隔、最大試行回数、タイムアウト値を確認し、状態変化を安全に監視します。
    Do While names.Exists(parentPid) And depth < 16
        chain = names(parentPid) & " (PID " & parentPid & ") > " & chain
        parentPid = parents(parentPid)
        depth = depth + 1
    Loop
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
    WScript.Echo chain
Next
