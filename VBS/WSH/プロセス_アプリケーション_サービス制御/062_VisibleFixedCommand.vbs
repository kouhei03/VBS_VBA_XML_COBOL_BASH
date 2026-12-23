' ファイル概要: 固定のWindowsバージョン照会を可視コンソールで実行します。
' 実行方法: cscript //nologo 062_VisibleFixedCommand.vbs
' 実行結果: 固定コマンドの可視実行例。処理結果や状態はコンソールに表示されます。
' 処理解説: WScript.Shellでコマンドを実行し、終了コードに応じて結果を処理します。
Option Explicit

Dim shell
Dim exitCode
Set shell = CreateObject("WScript.Shell")
' 処理: 外部コマンドを実行し、終了コードを取得します。
exitCode = shell.Run("cmd.exe /c ver", 1, True)
WScript.Echo "Visible fixed command exit code=" & exitCode
If exitCode <> 0 Then WScript.Quit exitCode
