' ファイル概要: プロセス許可リスト照合のみ。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 136_AuditProcessAllowlist.vbs <allowlist-file>
'   <>は必須引数、[]は省略可能な引数を示します。値を置き換えて入力してください。
' 実行結果: プロセス許可リスト照合のみ処理の結果やエラーをコンソールに表示します。

Option Explicit

Dim fso
Dim allowFile
Dim allowed
Dim line
Dim service
Dim processes
Dim process
Dim found
' 処理解説: 必要な引数の数が合わない場合、使い方を表示して終了します。
If WScript.Arguments.Count <> 1 Then WScript.Echo "Usage: cscript //nologo 136_AuditProcessAllowlist.vbs <allowlist-file>": WScript.Quit 2
Set fso = CreateObject("Scripting.FileSystemObject")
If Not fso.FileExists(WScript.Arguments(0)) Then WScript.Echo "Allowlist file not found.": WScript.Quit 1
Set allowed = CreateObject("Scripting.Dictionary")
' 処理解説: 辞書のキーは大文字・小文字を区別せず照合します。
allowed.CompareMode = vbTextCompare
Set allowFile = fso.OpenTextFile(WScript.Arguments(0),1,False)
Do Until allowFile.AtEndOfStream
    line = Trim(allowFile.ReadLine)
    If Len(line)>0 Then allowed(line)=True
Loop
allowFile.Close
Set service = GetObject("winmgmts:\\.\root\cimv2")
' 処理解説: WMIの Win32_Process を照会し、Name,ProcessId を取得します。
Set processes = service.ExecQuery("SELECT Name,ProcessId FROM Win32_Process")
For Each process In processes
    If Not allowed.Exists(process.Name) Then WScript.Echo "Not in allowlist: " & process.Name & " PID=" & process.ProcessId
Next
WScript.Echo "Audit only; no process was blocked."
