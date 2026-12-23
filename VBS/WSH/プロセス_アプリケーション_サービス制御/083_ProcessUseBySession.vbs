' ファイル概要: ローカルプロセスの件数をSessionIdごとに集計します。
' 実行方法: cscript //nologo 083_ProcessUseBySession.vbs
' 実行結果: SessionId別プロセス数の集計。処理結果や状態はコンソールに表示されます。
' 処理解説: WMIの照会結果を列挙し、条件に一致する情報を処理します。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim service
Dim processes
Dim process
Dim counts
Dim sessionKey

' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。

Set service = GetObject("winmgmts:\\.\root\cimv2")
' 処理: WMIの照会結果を処理します。
Set processes = service.ExecQuery("SELECT SessionId FROM Win32_Process")
Set counts = CreateObject("Scripting.Dictionary")
For Each process In processes
    sessionKey = CStr(process.SessionId)
    If Not counts.Exists(sessionKey) Then counts.Add sessionKey, 0
    counts(sessionKey) = counts(sessionKey) + 1
Next
For Each sessionKey In counts.Keys
    WScript.Echo "SessionId=" & sessionKey & " ProcessCount=" & counts(sessionKey)
Next
