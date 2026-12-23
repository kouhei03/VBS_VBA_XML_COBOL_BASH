' ファイル概要: 連続3回の状態確認フィルターのみ。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 199_ThreeFailureStatusFilter.vbs <service-name>
'   <>は必須引数、[]は省略可能な引数を示します。値を置き換えて入力してください。
' 実行結果: 連続3回の状態確認フィルターのみ処理の結果やエラーをコンソールに表示します。

' 連続3回の非実行状態をコンソールで検知します。自動復旧や通知送信は行いません。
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
Dim failures
Dim sample
Dim found
' 処理解説: 必要な引数の数が合わない場合、使い方を表示して終了します。
If WScript.Arguments.Count <> 1 Then
    WScript.Echo "Usage: cscript //nologo 199_ThreeFailureStatusFilter.vbs <service-name>"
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
failures = 0
For sample = 1 To 3
    ' 処理解説: WMIの Win32_Service を照会し、Name, State を取得します。
    Set services = service.ExecQuery("SELECT Name, State FROM Win32_Service")
    found = False

    ' =========================
    ' 照会結果反復ブロック
    ' =========================
    ' 詳細設定: 照会またはコレクションで取得した各要素を順番に処理し、表示、判定、集計、またはファイル出力を行います。

    For Each item In services
        If StrComp(item.Name, serviceName, vbTextCompare) = 0 Then
            found = True
            WScript.Echo "Sample " & sample & "=" & item.State
            If StrComp(item.State, "Running", vbTextCompare) = 0 Then
                failures = 0
            Else
                failures = failures + 1
            End If
            Exit For
        End If
    Next
    If Not found Then
        WScript.Echo "Service not found."
        WScript.Quit 3
    End If
    ' 処理解説: 次の処理まで指定されたミリ秒だけ待機します。
    If sample < 3 Then WScript.Sleep 5000
Next
If failures = 3 Then
    WScript.Echo "ALERT: not Running in all 3 samples; no action was taken."
Else
    WScript.Echo "No three-consecutive-sample failure."
End If
