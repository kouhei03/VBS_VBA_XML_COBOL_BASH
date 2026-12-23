' ファイル概要: 固定のFileSystemObject COMクラスを生成し、TEMPパス照会メソッドだけを呼び出します。
' 実行方法: cscript //nologo 078_FixedComObjectDemo.vbs
' 実行結果: FileSystemObjectの固定COM呼び出し例。処理結果や状態はコンソールに表示されます。
' 処理解説: FileSystemObjectで対象パスを確認し、ファイルやフォルダーを処理します。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。
Dim fso
Dim tempFolder
' 処理: FileSystemObjectの固定COM呼び出し例。
Set fso = CreateObject("Scripting.FileSystemObject")
Set tempFolder = fso.GetSpecialFolder(2)
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
WScript.Echo "COM object=" & TypeName(fso)
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
WScript.Echo "TEMP=" & tempFolder.Path
