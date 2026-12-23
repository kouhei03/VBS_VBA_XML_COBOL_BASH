' ファイル概要: Notepad最小化起動の固定例。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 103_LaunchNotepadMinimized.vbs
' 実行結果: Notepad最小化起動の固定例処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。
Dim shell
Dim pid
Set shell = CreateObject("WScript.Shell")
' 処理解説: ウィンドウ表示形式7で最小化を指定し、終了を待たずに制御を戻します。
pid = shell.Run("notepad.exe", 7, False)
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
WScript.Echo "Notepad launch requested in minimized mode; return value=" & pid
