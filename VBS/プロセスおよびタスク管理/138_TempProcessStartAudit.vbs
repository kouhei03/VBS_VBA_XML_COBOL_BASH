' ファイル概要: TEMP配下プロセス起動情報照会。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 138_TempProcessStartAudit.vbs
' 実行結果: TEMP配下プロセス起動情報照会処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim service
Dim processes
Dim process
Dim shell
Dim tempPath
Dim pathValue
Dim found

' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。

Set service = GetObject("winmgmts:\\.\root\cimv2")
' 処理解説: WMIの Win32_Process を照会し、Name,ProcessId,ExecutablePath,CreationDate を取得します。
Set processes = service.ExecQuery("SELECT Name,ProcessId,ExecutablePath,CreationDate FROM Win32_Process")
Set shell = CreateObject("WScript.Shell")
tempPath = LCase(shell.ExpandEnvironmentStrings("%TEMP%"))
found = False
For Each process In processes
    If Not IsNull(process.ExecutablePath) Then
        pathValue = LCase(process.ExecutablePath)
        If Left(pathValue, Len(tempPath)) = tempPath Then
            WScript.Echo process.Name & " PID=" & process.ProcessId & " Created=" & process.CreationDate
            found = True
        End If
    End If
Next
If Not found Then WScript.Echo "No process image under the current TEMP path was found."
