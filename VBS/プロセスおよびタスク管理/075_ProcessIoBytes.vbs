' ファイル概要: 指定プロセスのI/O読み書き量。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 075_ProcessIoBytes.vbs <process.exe>
'   <>は必須引数、[]は省略可能な引数を示します。値を置き換えて入力してください。
' 実行結果: 対象プロセスの名前、PID、I/O操作数と転送量を表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim service
Dim processName
Dim validator
Dim records
Dim process
Dim fieldName
Dim value
' 処理解説: 必要な引数の数が合わない場合、使い方を表示して終了します。
If WScript.Arguments.Count <> 1 Then
    WScript.Echo "Usage: cscript //nologo 075_ProcessIoBytes.vbs <process.exe>"
    WScript.Quit 2
End If
processName = WScript.Arguments(0)
Set validator = New RegExp
' 処理解説: 引数に許可する文字を限定して名前を検証します。
validator.Pattern = "^[A-Za-z0-9_.-]+$"
If Not validator.Test(processName) Then
    WScript.Echo "Use a simple executable name such as notepad.exe."
    WScript.Quit 2
End If

' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。

Set service = GetObject("winmgmts:\\.\root\cimv2")
' 処理解説: WMIの Win32_Process を照会し、Name, ProcessId, ReadOperationCount, WriteOperationCount, ReadTransferCount, WriteTransferCount を取得します。
Set records = service.ExecQuery("SELECT Name, ProcessId, ReadOperationCount, WriteOperationCount, ReadTransferCount, WriteTransferCount FROM Win32_Process WHERE Name = '" & processName & "'")
If records.Count = 0 Then
    WScript.Echo "Process not found: " & processName
    WScript.Quit 1
End If
For Each process In records
    WScript.Echo "Name=" & process.Name & " PID=" & process.ProcessId
    For Each fieldName In Array("ReadOperationCount", "WriteOperationCount", "ReadTransferCount", "WriteTransferCount")
        value = process.Properties_.Item(fieldName).Value
        If IsNull(value) Then
            WScript.Echo fieldName & "=(not reported)"
        Else
            WScript.Echo fieldName & "=" & value
        End If
    Next
Next
