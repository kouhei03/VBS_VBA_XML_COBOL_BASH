' ファイル概要: Notepad最小化起動の固定例。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 103_LaunchNotepadMinimized.vbs
' 実行結果: Notepad最小化起動の固定例処理の結果やエラーをコンソールに表示します。

Option Explicit

Dim shell
Dim pid
Set shell = CreateObject("WScript.Shell")
' 処理解説: ウィンドウ表示形式7で最小化を指定し、終了を待たずに制御を戻します。
pid = shell.Run("notepad.exe", 7, False)
WScript.Echo "Notepad launch requested in minimized mode; return value=" & pid
