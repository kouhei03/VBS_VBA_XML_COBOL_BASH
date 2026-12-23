' ファイル概要: サービスがRunningになるまで最大60秒ポーリングします（サービス制御なし）。
' 実行方法: Usage: cscript //nologo 093_WaitForServiceRunning.vbs <service-name>
' 実行結果: サービスがRunningになるまで最大60秒待機。処理結果や状態はコンソールに表示されます。
' 処理解説: WMIの照会結果を列挙し、条件に一致する情報を処理します。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim name
Dim re
Dim service
Dim deadline
Dim records
Dim item
' 引数の数を検証し、誤った呼び出しではUsageを表示して終了します。
If WScript.Arguments.Count <> 1 Then
    WScript.Echo "Usage: cscript //nologo 093_WaitForServiceRunning.vbs <service-name>"
    WScript.Quit 2
End If
name = WScript.Arguments(0)
Set re = New RegExp
re.Pattern = "^[A-Za-z0-9_.-]+$"
If Not re.Test(name) Then WScript.Quit 2

' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。

Set service = GetObject("winmgmts:\\.\root\cimv2")
deadline = DateAdd("s", 60, Now)
Do While Now < deadline
    ' 処理: WMIに問い合わせて対象情報を取得します。
    Set records = service.ExecQuery("SELECT State FROM Win32_Service WHERE Name='" & name & "'")
    If records.Count = 0 Then WScript.Echo "Service not found: " & name: WScript.Quit 1
    For Each item In records
        If item.State = "Running" Then
            WScript.Echo name & " is Running."
            WScript.Quit 0
        End If
    Next
    WScript.Sleep 1000
Loop
WScript.Echo "Timed out waiting for Running state; service was not started."
WScript.Quit 1
