' ファイル概要: 期限付きサービス状態ポーリング。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 186_BoundedServicePoll.vbs <service-name> <duration-1-300> <interval-1-30>
'   <>は必須引数、[]は省略可能な引数を示します。値を置き換えて入力してください。
' 実行結果: 期限付きサービス状態ポーリング処理の結果やエラーをコンソールに表示します。

' サービス状態を最大300秒、指定間隔で読み取ります。復旧操作は行いません。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: この処理で使用するオブジェクト、引数、集計結果、パス等の型をVBScriptの実行前に明示します。
Dim serviceName
Dim duration
Dim intervalSeconds
Dim validator
Dim service
Dim services
Dim item
Dim startTime
Dim found
' 処理解説: 必要な引数の数が合わない場合、使い方を表示して終了します。
If WScript.Arguments.Count <> 3 Then
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得情報、エラー内容をコンソールへ整形して出力します。文字列連結時は改行やタブを適切に使います。
    WScript.Echo "Usage: cscript //nologo 186_BoundedServicePoll.vbs <service-name> <duration-1-300> <interval-1-30>"
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 処理不能または検証失敗時の終了コードと、呼び出し元へ伝えるメッセージを設定してスクリプトを停止します。
    WScript.Quit 2
End If
serviceName = Trim(WScript.Arguments(0))
Set validator = New RegExp
' 処理解説: 引数に許可する文字を限定して名前を検証します。
validator.Pattern = "^[A-Za-z0-9_.-]+$"
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 事前条件、ファイルやサービスの存在状態、取得値を判定し、該当時と非該当時の処理を分岐します。
If Not validator.Test(serviceName) Or Not IsNumeric(WScript.Arguments(1)) Or Not IsNumeric(WScript.Arguments(2)) Then
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得情報、エラー内容をコンソールへ整形して出力します。文字列連結時は改行やタブを適切に使います。
    WScript.Echo "Invalid arguments."
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 処理不能または検証失敗時の終了コードと、呼び出し元へ伝えるメッセージを設定してスクリプトを停止します。
    WScript.Quit 2
End If
duration = CLng(WScript.Arguments(1))
intervalSeconds = CLng(WScript.Arguments(2))
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 事前条件、ファイルやサービスの存在状態、取得値を判定し、該当時と非該当時の処理を分岐します。
If duration < 1 Or duration > 300 Or intervalSeconds < 1 Or intervalSeconds > 30 Then
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得情報、エラー内容をコンソールへ整形して出力します。文字列連結時は改行やタブを適切に使います。
    WScript.Echo "Duration or interval is outside the permitted range."
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 処理不能または検証失敗時の終了コードと、呼び出し元へ伝えるメッセージを設定してスクリプトを停止します。
    WScript.Quit 2
End If
' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続してローカルコンピューターのサービス情報を取得します。変更操作が必要な場合は、対象クラスと権限に注意します。
Set service = GetObject("winmgmts:\\.\root\cimv2")
startTime = Now
Do
    ' 処理解説: WMIの Win32_Service を照会し、Name, State を取得します。
    Set services = service.ExecQuery("SELECT Name, State FROM Win32_Service")
    found = False
' =========================
' 照会結果反復ブロック
' =========================
' 詳細設定: 照会またはコレクションで取得した各要素を順番に処理し、表示、判定、集計、またはファイル出力を行います。
    For Each item In services
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 事前条件、ファイルやサービスの存在状態、取得値を判定し、該当時と非該当時の処理を分岐します。
        If StrComp(item.Name, serviceName, vbTextCompare) = 0 Then
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得情報、エラー内容をコンソールへ整形して出力します。文字列連結時は改行やタブを適切に使います。
            WScript.Echo CStr(Now) & vbTab & item.Name & vbTab & item.State
            found = True
            Exit For
        End If
    Next
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 事前条件、ファイルやサービスの存在状態、取得値を判定し、該当時と非該当時の処理を分岐します。
    If Not found Then
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得情報、エラー内容をコンソールへ整形して出力します。文字列連結時は改行やタブを適切に使います。
        WScript.Echo "Service not found: " & serviceName
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 処理不能または検証失敗時の終了コードと、呼び出し元へ伝えるメッセージを設定してスクリプトを停止します。
        WScript.Quit 3
    End If
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 事前条件、ファイルやサービスの存在状態、取得値を判定し、該当時と非該当時の処理を分岐します。
    If DateDiff("s", startTime, Now) >= duration Then Exit Do
    ' 処理解説: 次の処理まで指定されたミリ秒だけ待機します。
    WScript.Sleep intervalSeconds * 1000
Loop
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得情報、エラー内容をコンソールへ整形して出力します。文字列連結時は改行やタブを適切に使います。
WScript.Echo "Monitoring finished; no service action was taken."
