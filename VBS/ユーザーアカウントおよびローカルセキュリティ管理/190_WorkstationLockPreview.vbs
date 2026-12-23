' ファイル概要: 端末ロックのプレビューを表示する（ロックなし）。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 190_WorkstationLockPreview.vbs
' 実行結果: 端末ロックのプレビューを表示する（ロックなし）処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
WScript.Echo "Workstation lock preview."
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
WScript.Echo "No lock command was issued; review local policy and user impact before locking."
