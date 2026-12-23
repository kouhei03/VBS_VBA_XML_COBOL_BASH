' ファイル概要: サービス実行ファイルのローカル署名確認。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 170_ServiceBinarySignatureStatus.vbs <service-name>
'   <>は必須引数、[]は省略可能な引数を示します。値を置き換えて入力してください。
' 実行結果: サービス実行ファイルのローカル署名確認処理の結果やエラーをコンソールに表示します。

' 指定サービスの実行ファイル署名状態をローカルで検証します。サービス設定は変更しません。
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
Dim rawPath
Dim executablePath
Dim exePosition
Dim quotePosition
Dim shell
Dim psCommand
Dim commandLine
Dim process
Dim line
' 処理解説: 必要な引数の数が合わない場合、使い方を表示して終了します。
If WScript.Arguments.Count <> 1 Then
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得情報、エラー内容をコンソールへ整形して出力します。文字列連結時は改行やタブを適切に使います。
    WScript.Echo "Usage: cscript //nologo 170_ServiceBinarySignatureStatus.vbs <service-name>"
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
If Not validator.Test(serviceName) Then
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得情報、エラー内容をコンソールへ整形して出力します。文字列連結時は改行やタブを適切に使います。
    WScript.Echo "Invalid service name."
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
' 処理解説: WMIの Win32_Service を照会し、Name, PathName を取得します。
Set services = service.ExecQuery("SELECT Name, PathName FROM Win32_Service")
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
        found = True
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 事前条件、ファイルやサービスの存在状態、取得値を判定し、該当時と非該当時の処理を分岐します。
        If IsNull(item.PathName) Then
            rawPath = ""
        Else
            rawPath = Trim(CStr(item.PathName))
        End If
        executablePath = ""
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 事前条件、ファイルやサービスの存在状態、取得値を判定し、該当時と非該当時の処理を分岐します。
        If Len(rawPath) > 0 And Left(rawPath, 1) = Chr(34) Then
            quotePosition = InStr(2, rawPath, Chr(34))
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 事前条件、ファイルやサービスの存在状態、取得値を判定し、該当時と非該当時の処理を分岐します。
            If quotePosition > 2 Then executablePath = Mid(rawPath, 2, quotePosition - 2)
        Else
            exePosition = InStr(1, LCase(rawPath), ".exe", vbBinaryCompare)
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 事前条件、ファイルやサービスの存在状態、取得値を判定し、該当時と非該当時の処理を分岐します。
            If exePosition > 0 Then executablePath = Left(rawPath, exePosition + 3)
        End If
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 事前条件、ファイルやサービスの存在状態、取得値を判定し、該当時と非該当時の処理を分岐します。
        If Len(executablePath) = 0 Then
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得情報、エラー内容をコンソールへ整形して出力します。文字列連結時は改行やタブを適切に使います。
            WScript.Echo "Could not extract an executable .exe path from: " & rawPath
            Exit For
        Else
            Set shell = CreateObject("WScript.Shell")
            executablePath = shell.ExpandEnvironmentStrings(executablePath)
            psCommand = "Get-AuthenticodeSignature -LiteralPath '" & Replace(executablePath, "'", "''") & "' | Select-Object Status,@{Name='Publisher';Expression={$_.SignerCertificate.Subject}} | Format-List"
            commandLine = "powershell.exe -NoProfile -NonInteractive -Command " & Chr(34) & psCommand & Chr(34)
            ' 処理解説: 外部プロセスを起動し、出力ストリームと終了コードを取得できるオブジェクトを受け取ります。
            Set process = shell.Exec(commandLine)
' =========================
' 待機・ポーリングブロック
' =========================
' 詳細設定: 状態変化を一定間隔で繰り返し確認します。終了条件、上限、間隔、タイムアウト値を確認して無限ループを防ぎます。
            Do While Not process.StdOut.AtEndOfStream
                line = process.StdOut.ReadLine
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得情報、エラー内容をコンソールへ整形して出力します。文字列連結時は改行やタブを適切に使います。
                WScript.Echo line
            Loop
' =========================
' 待機・ポーリングブロック
' =========================
' 詳細設定: 状態変化を一定間隔で繰り返し確認します。終了条件、上限、間隔、タイムアウト値を確認して無限ループを防ぎます。
            Do While Not process.StdErr.AtEndOfStream
                line = process.StdErr.ReadLine
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得情報、エラー内容をコンソールへ整形して出力します。文字列連結時は改行やタブを適切に使います。
                WScript.Echo "ERROR: " & line
            Loop
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 処理不能または検証失敗時の終了コードと、呼び出し元へ伝えるメッセージを設定してスクリプトを停止します。
            If process.ExitCode <> 0 Then WScript.Quit process.ExitCode
        End If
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
