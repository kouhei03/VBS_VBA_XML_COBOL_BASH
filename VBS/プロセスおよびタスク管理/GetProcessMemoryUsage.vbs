' ファイル概要: プロセスごとの物理・仮想メモリ使用量を取得する。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo GetProcessMemoryUsage.vbs
' 実行結果: プロセスごとの物理・仮想メモリ使用量を取得する処理の結果やエラーをコンソールに表示します。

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
' 処理解説: WMIの Win32_Process を照会し、Name, ProcessId, WorkingSetSize, VirtualSize を取得します。
Set processes = service.ExecQuery( _
    "SELECT Name, ProcessId, WorkingSetSize, VirtualSize FROM Win32_Process")

WScript.Echo "Process name" & vbTab & "PID" & vbTab & _
    "Working set (bytes)" & vbTab & "Virtual size (bytes)"
For Each process In processes
    WScript.Echo process.Name & vbTab & process.ProcessId & vbTab & _
        ByteCount(process.WorkingSetSize) & vbTab & _
        ByteCount(process.VirtualSize)
Next

Function ByteCount(value)
    If IsNull(value) Or IsEmpty(value) Then
        ByteCount = "N/A"
    Else
        ByteCount = FormatNumber(CDbl(value), 0)
    End If
End Function
