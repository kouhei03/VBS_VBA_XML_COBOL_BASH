' ファイル概要: 終了コードと一般的な説明の表示。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 193_ServiceExitCodeGuide.vbs <service-name>
'   <>は必須引数、[]は省略可能な引数を示します。値を置き換えて入力してください。
' 実行結果: 終了コードと一般的な説明の表示処理の結果やエラーをコンソールに表示します。

' サービスの終了コードを取得し、よくあるWin32コードの説明を表示します。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: この処理で使用するオブジェクト、引数、集計結果、パス等の型をVBScriptの実行前に明示します。

Dim serviceName
Dim validator
Dim service
Dim services
Dim item
Dim found
Dim codeValue
Dim description
' 処理解説: 必要な引数の数が合わない場合、使い方を表示して終了します。
If WScript.Arguments.Count <> 1 Then
    WScript.Echo "Usage: cscript //nologo 193_ServiceExitCodeGuide.vbs <service-name>"
    WScript.Quit 2
End If
serviceName = Trim(WScript.Arguments(0))
Set validator = New RegExp
' 処理解説: 引数に許可する文字を限定して名前を検証します。
validator.Pattern = "^[A-Za-z0-9_.-]+$"
If Not validator.Test(serviceName) Then
    WScript.Echo "Invalid service name."
    WScript.Quit 2
End If

' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続してローカルコンピューターのサービス情報を取得します。変更操作が必要な場合は、対象クラスと権限に注意します。

Set service = GetObject("winmgmts:\\.\root\cimv2")
' 処理解説: WMIの Win32_Service を照会し、Name, State, ExitCode, ServiceSpecificExitCode を取得します。
Set services = service.ExecQuery("SELECT Name, State, ExitCode, ServiceSpecificExitCode FROM Win32_Service")
found = False

' =========================
' 照会結果反復ブロック
' =========================
' 詳細設定: 照会またはコレクションで取得した各要素を順番に処理し、表示、判定、集計、またはファイル出力を行います。

For Each item In services
    If StrComp(item.Name, serviceName, vbTextCompare) = 0 Then
        codeValue = CLng(item.ExitCode)
        description = "Unmapped Win32 service exit code"
        Select Case codeValue
        Case 0: description = "The operation completed successfully."
        Case 2: description = "The system cannot find the file specified."
        Case 5: description = "Access is denied."
        Case 1053: description = "The service did not respond to the start or control request in time."
        Case 1067: description = "The process terminated unexpectedly."
        Case 1068: description = "A dependency service or group failed to start."
        End Select
        WScript.Echo "State=" & item.State & " ExitCode=" & codeValue & " Meaning=" & description
        WScript.Echo "ServiceSpecificExitCode=" & item.ServiceSpecificExitCode
        found = True
        Exit For
    End If
Next
If Not found Then
    WScript.Echo "Service not found."
    WScript.Quit 3
End If
