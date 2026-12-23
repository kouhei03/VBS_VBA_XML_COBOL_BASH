' ファイル概要: 固定のWindowsバージョン照会を可視コンソールで実行します。
' 実行方法: cscript //nologo 062_VisibleFixedCommand.vbs
' 実行結果: 固定コマンドの可視実行例。処理結果や状態はコンソールに表示されます。
' 処理解説: WScript.Shellでコマンドを実行し、終了コードに応じて結果を処理します。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。
Dim shell
Dim exitCode
Set shell = CreateObject("WScript.Shell")
' 処理: 外部コマンドを実行し、終了コードを取得します。
exitCode = shell.Run("cmd.exe /c ver", 1, True)
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
WScript.Echo "Visible fixed command exit code=" & exitCode
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 正常終了または検証失敗時の終了コードを設定し、呼び出し元へ処理結果を伝えてスクリプトを停止します。
If exitCode <> 0 Then WScript.Quit exitCode
