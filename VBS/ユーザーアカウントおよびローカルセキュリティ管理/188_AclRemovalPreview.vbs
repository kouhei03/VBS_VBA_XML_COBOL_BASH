' ファイル概要: アクセス権を削除する対象を確認する（変更なし）。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 188_AclRemovalPreview.vbs <file-or-folder> <principal>
'   <>は必須引数、[]は省略可能な引数を示します。値を置き換えて入力してください。
' 実行結果: アクセス権を削除する対象を確認する（変更なし）処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim targetPath
Dim principal
Dim fso
' 処理解説: 必要な引数の数が合わない場合、使い方を表示して終了します。
If WScript.Arguments.Count <> 2 Then
    WScript.Echo "Usage: cscript //nologo 188_AclRemovalPreview.vbs <file-or-folder> <principal>"
    WScript.Quit 2
End If
targetPath = WScript.Arguments(0)
principal = WScript.Arguments(1)
If Left(targetPath, 2) = "\\" Then
    WScript.Echo "UNC paths are not allowed in this local-only preview."
    WScript.Quit 2
End If

' =========================
' ファイルシステムオブジェクト初期化ブロック
' =========================
' 詳細設定: CreateObjectでFileSystemObjectを生成し、パス解決、存在確認、読込、書込、コピー、移動、削除を行います。

Set fso = CreateObject("Scripting.FileSystemObject")
If Not fso.FileExists(targetPath) And Not fso.FolderExists(targetPath) Then
    WScript.Echo "Target path does not exist."
    WScript.Quit 1
End If
If Len(principal) = 0 Or Len(principal) > 256 Then
    WScript.Echo "Principal name length is invalid."
    WScript.Quit 2
End If
WScript.Echo "READ-ONLY ACL preview; no permission was removed or reset."
WScript.Echo "Target: " & targetPath
WScript.Echo "Principal to review: " & principal
