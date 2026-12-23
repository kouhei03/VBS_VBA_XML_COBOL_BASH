' ファイル概要: WindowsのTEMP配下にランダム名の一意な作業フォルダーを作成します。自動削除はしません。
' 実行方法: cscript //nologo 027_CreateTempFolder.vbs
' 実行結果: TEMP配下の一意な作業フォルダー作成。処理結果や状態はコンソールに表示されます。
' 処理解説: FileSystemObjectで対象パスを確認し、ファイルやフォルダーを処理します。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim fso
Dim tempRoot
Dim path
Dim attempts
' 処理: TEMP配下の一意な作業フォルダー作成。
Set fso = CreateObject("Scripting.FileSystemObject")
tempRoot = fso.GetSpecialFolder(2).Path
For attempts = 1 To 10
    path = fso.BuildPath(tempRoot, "wsh_work_" & fso.GetTempName)
    If Not fso.FolderExists(path) And Not fso.FileExists(path) Then
        fso.CreateFolder path
        WScript.Echo path
        WScript.Quit 0
    End If
Next
WScript.Echo "Could not create a unique temporary folder."
WScript.Quit 1
