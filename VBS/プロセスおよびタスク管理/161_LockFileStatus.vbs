' ファイル概要: ロックファイル状態照会。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 161_LockFileStatus.vbs
' 実行結果: ロックファイル状態照会処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim fso
Dim shell
Dim lockPath

' =========================
' ファイルシステムオブジェクト初期化ブロック
' =========================
' 詳細設定: CreateObjectでFileSystemObjectを生成し、パス解決、存在確認、読込、書込、コピー、移動、削除を行います。

Set fso=CreateObject("Scripting.FileSystemObject")
Set shell=CreateObject("WScript.Shell")
' 処理解説: TEMPにある固定名のロックファイルを確認します。ファイルの作成・削除はしません。
lockPath=shell.ExpandEnvironmentStrings("%TEMP%") & "\vbs-process-example.lock"
If fso.FileExists(lockPath) Then
    WScript.Echo "Lock file exists: " & lockPath
Else
    WScript.Echo "No lock file exists."
End If
