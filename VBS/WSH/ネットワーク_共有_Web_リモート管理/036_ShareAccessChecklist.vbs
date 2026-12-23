' ファイル概要: 指定した単一UNC共有へのアクセスを確認し、読み取り専用の診断項目を表示します。
' 実行方法: Usage: cscript //nologo 036_ShareAccessChecklist.vbs <UNC-share-path>
' 実行結果: 単一UNC共有へのアクセス確認と診断項目表示。処理結果や状態はコンソールに表示されます。
' 処理解説: 外部コマンドの標準出力・標準エラーを読み取って結果を処理します。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim path
Dim re
Dim fso
Dim shell
Dim runner
' 引数の数を検証し、誤った呼び出しではUsageを表示して終了します。
If WScript.Arguments.Count <> 1 Then
    WScript.Echo "Usage: cscript //nologo 036_ShareAccessChecklist.vbs <UNC-share-path>"
    WScript.Quit 2
End If
path = WScript.Arguments(0)
Set re = New RegExp
re.Pattern = "^\\\\[A-Za-z0-9.-]+\\[A-Za-z0-9_$.-]+(?:\\[A-Za-z0-9 _.$-]+)*$"
If Not re.Test(path) Then
    WScript.Echo "Provide one simple UNC share path."
    WScript.Quit 2
End If

' =========================
' ファイルシステムオブジェクト初期化ブロック
' =========================
' 詳細設定: CreateObjectでFileSystemObjectを生成し、パス解決、存在確認、読込、書込、コピー、移動、削除を行います。

Set fso = CreateObject("Scripting.FileSystemObject")
WScript.Echo "SharePath=" & path
If fso.FolderExists(path) Then
    WScript.Echo "Share access: available"
Else
    WScript.Echo "Share access: unavailable or access denied"
End If
Set shell = CreateObject("WScript.Shell")
' 処理: 外部コマンドの出力を読み取ります。
Set runner = shell.Exec("net.exe use")
Do While Not runner.StdOut.AtEndOfStream
    WScript.Echo runner.StdOut.ReadLine
Loop
WScript.Echo "Also check name resolution, VPN state, server availability, and assigned permissions."
