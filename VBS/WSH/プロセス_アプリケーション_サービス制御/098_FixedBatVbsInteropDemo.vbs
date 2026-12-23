' ファイル概要: 一時BATを生成して固定のver照会だけを同期実行し、終了後に削除する連携デモです。
' 実行方法: cscript //nologo 098_FixedBatVbsInteropDemo.vbs
' 実行結果: 固定の`ver`照会によるBAT/VBS連携デモ。処理結果や状態はコンソールに表示されます。
' 処理解説: WScript.Shellでコマンドを実行し、終了コードに応じて結果を処理します。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim fso
Dim shell
Dim batPath
Dim bat
Dim exitCode

' =========================
' ファイルシステムオブジェクト初期化ブロック
' =========================
' 詳細設定: CreateObjectでFileSystemObjectを生成し、パス解決、存在確認、読込、書込、コピー、移動、削除を行います。

Set fso = CreateObject("Scripting.FileSystemObject")
Set shell = CreateObject("WScript.Shell")
batPath = fso.BuildPath(fso.GetSpecialFolder(2).Path, "wsh-098-fixed-demo.bat")
If fso.FileExists(batPath) Then
    WScript.Echo "Demo file already exists; inspect before removal: " & batPath
    WScript.Quit 1
End If
Set bat = fso.CreateTextFile(batPath, False, False)
bat.WriteLine "@echo off"
bat.WriteLine "ver"
bat.Close
' 処理: 外部コマンドを実行し、終了コードを取得します。
exitCode = shell.Run("cmd.exe /c """ & batPath & """", 1, True)
If fso.FileExists(batPath) Then fso.DeleteFile batPath, True
WScript.Echo "Fixed BAT exit code=" & exitCode
If exitCode <> 0 Then WScript.Quit exitCode
