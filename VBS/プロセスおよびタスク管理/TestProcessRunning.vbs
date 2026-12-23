' ファイル概要: 指定名のプロセスが実行中か確認する。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo TestProcessRunning.vbs <process-name>
'   <>は必須引数、[]は省略可能な引数を示します。値を置き換えて入力してください。
' 実行結果: 指定名のプロセスが実行中か確認する処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim service
Dim processes
Dim process
Dim processName
Dim found
Dim matchCount

' 処理解説: 必要な引数の数が合わない場合、使い方を表示して終了します。
If WScript.Arguments.Count <> 1 Then
    WScript.Echo "Usage: cscript //nologo TestProcessRunning.vbs <process-name>"
    WScript.Quit 2
End If

processName = Trim(WScript.Arguments(0))
If Len(processName) = 0 Then
    WScript.Echo "Process name must not be empty."
    WScript.Quit 2
End If

' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。

Set service = GetObject("winmgmts:\\.\root\cimv2")
' 処理解説: WMIの Win32_Process を照会し、Name, ProcessId を取得します。
Set processes = service.ExecQuery( _
    "SELECT Name, ProcessId FROM Win32_Process")

found = False
matchCount = 0
For Each process In processes
    If StrComp(process.Name, processName, vbTextCompare) = 0 Then
        found = True
        matchCount = matchCount + 1
        WScript.Echo process.Name & " is running (PID " & process.ProcessId & ")."
    End If
Next

If Not found Then
    WScript.Echo processName & " is not running."
End If
WScript.Echo "Matching process count: " & matchCount
