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
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
If fso.FileExists(batPath) Then
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
    WScript.Echo "Demo file already exists; inspect before removal: " & batPath
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 正常終了または検証失敗時の終了コードを設定し、呼び出し元へ処理結果を伝えてスクリプトを停止します。
    WScript.Quit 1
End If
' =========================
' テキストファイル作成ブロック
' =========================
' 詳細設定: 出力先の上書き可否、文字コード、改行形式を確認してから新規ファイルへ書き込みます。
Set bat = fso.CreateTextFile(batPath, False, False)
bat.WriteLine "@echo off"
bat.WriteLine "ver"
bat.Close
' 処理: 外部コマンドを実行し、終了コードを取得します。
exitCode = shell.Run("cmd.exe /c """ & batPath & """", 1, True)
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
If fso.FileExists(batPath) Then fso.DeleteFile batPath, True
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
WScript.Echo "Fixed BAT exit code=" & exitCode
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 正常終了または検証失敗時の終了コードを設定し、呼び出し元へ処理結果を伝えてスクリプトを停止します。
If exitCode <> 0 Then WScript.Quit exitCode
