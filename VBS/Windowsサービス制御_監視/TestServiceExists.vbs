' ファイル概要: 指定サービスの存在を確認する。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo TestServiceExists.vbs <service-name>
'   <>は必須引数、[]は省略可能な引数を示します。値を置き換えて入力してください。
' 実行結果: 指定サービスの存在を確認する処理の結果やエラーをコンソールに表示します。

Option Explicit

Dim service
Dim services
Dim item
Dim serviceName
' 処理解説: 必要な引数の数が合わない場合、使い方を表示して終了します。
If WScript.Arguments.Count <> 1 Then
    WScript.Echo "Usage: cscript //nologo TestServiceExists.vbs <service-name>"
    WScript.Quit 2
End If
serviceName = Trim(WScript.Arguments(0))
If Len(serviceName) = 0 Then
    WScript.Echo "Service name must not be empty."
    WScript.Quit 2
End If

Set service = GetObject("winmgmts:\\.\root\cimv2")
' 処理解説: WMIの Win32_Service を照会し、Name を取得します。
Set services = service.ExecQuery("SELECT Name FROM Win32_Service")
For Each item In services
    If StrComp(item.Name, serviceName, vbTextCompare) = 0 Then
        WScript.Echo "Service exists: " & item.Name
        WScript.Quit 0
    End If
Next
WScript.Echo "Service not found: " & serviceName
WScript.Quit 3
