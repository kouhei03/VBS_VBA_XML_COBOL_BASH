' ファイル概要: SMTP送信の代わりにローカルログへ日時付きアラートを書き込みます。
' 実行方法: Usage: cscript //nologo 020_LocalAlertLog.vbs <log-file> <message>
' 実行結果: SMTP送信の代替となるローカルアラート記録。処理結果や状態はコンソールに表示されます。
' 処理解説: FileSystemObjectで対象パスを確認し、ファイルやフォルダーを処理します。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim fso
Dim path
Dim message
Dim output
' 引数の数を検証し、誤った呼び出しではUsageを表示して終了します。
If WScript.Arguments.Count <> 2 Then
    WScript.Echo "Usage: cscript //nologo 020_LocalAlertLog.vbs <log-file> <message>"
    WScript.Quit 2
End If

' =========================
' ファイルシステムオブジェクト初期化ブロック
' =========================
' 詳細設定: CreateObjectでFileSystemObjectを生成し、パス解決、存在確認、読込、書込、コピー、移動、削除を行います。

Set fso = CreateObject("Scripting.FileSystemObject")
path = fso.GetAbsolutePathName(WScript.Arguments(0))
message = Replace(Replace(WScript.Arguments(1), vbCr, " "), vbLf, " ")
' 処理: 入力ファイルを開きます。
Set output = fso.OpenTextFile(path, 8, True, True)
output.WriteLine Now & vbTab & "ALERT" & vbTab & message
output.Close
WScript.Echo "Local alert recorded: " & path
