' ファイル概要: ファイルが他プロセスに占有されていないか、指定秒数以内で再試行します。
' 実行方法: Usage: cscript //nologo 030_WaitForFileUnlock.vbs <file> <timeout-seconds-1..300>
' 実行結果: ファイルが利用可能になるまでの期限付き再試行。処理結果や状態はコンソールに表示されます。
' 処理解説: FileSystemObjectで対象パスを確認し、ファイルやフォルダーを処理します。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim fso
Dim path
Dim timeout
Dim started
Dim file
Dim locked
Dim attempt
' 引数の数を検証し、誤った呼び出しではUsageを表示して終了します。
If WScript.Arguments.Count <> 2 Then
    WScript.Echo "Usage: cscript //nologo 030_WaitForFileUnlock.vbs <file> <timeout-seconds-1..300>"
    WScript.Quit 2
End If
If Not IsNumeric(WScript.Arguments(1)) Then
    WScript.Echo "Timeout must be numeric."
    WScript.Quit 2
End If

' =========================
' ファイルシステムオブジェクト初期化ブロック
' =========================
' 詳細設定: CreateObjectでFileSystemObjectを生成し、パス解決、存在確認、読込、書込、コピー、移動、削除を行います。

Set fso = CreateObject("Scripting.FileSystemObject")
path = fso.GetAbsolutePathName(WScript.Arguments(0))
If CDbl(WScript.Arguments(1)) < 1 Or CDbl(WScript.Arguments(1)) > 300 Then WScript.Quit 2
timeout = CLng(WScript.Arguments(1))
If Not fso.FileExists(path) Then WScript.Quit 2
started = Timer
Do
    locked = False
    On Error Resume Next
    ' 処理: 入力ファイルを開いて内容を読み取ります。
    Set file = fso.OpenTextFile(path, 8, False)
    If Err.Number <> 0 Then
        locked = True
        Err.Clear
    Else
        file.Close
    End If
    On Error GoTo 0
    If Not locked Then
        WScript.Echo "File is available: " & path
        WScript.Quit 0
    End If
    WScript.Sleep 1000
Loop While (Timer - started + 86400) Mod 86400 < timeout
WScript.Echo "Timed out waiting for file: " & path
WScript.Quit 1
