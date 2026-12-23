' ファイル概要: 指定フォルダー内の古いファイルの件数と容量を集計する（削除なし）。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 166_LogRotationPreflight.vbs <folder> <age-days 1-3650>
'   <>は必須引数、[]は省略可能な引数を示します。値を置き換えて入力してください。
' 実行結果: 指定フォルダー内の古いファイルの件数と容量を集計する（削除なし）処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim folderPath
Dim ageDays
Dim fso
Dim folder
Dim fileItem
Dim cutoff
Dim oldCount
Dim oldBytes
' 処理解説: 必要な引数の数が合わない場合、使い方を表示して終了します。
If WScript.Arguments.Count <> 2 Then
    WScript.Echo "Usage: cscript //nologo 166_LogRotationPreflight.vbs <folder> <age-days 1-3650>"
    WScript.Quit 2
End If
folderPath = WScript.Arguments(0)
If Not ParseDays(WScript.Arguments(1), ageDays) Then
    WScript.Echo "Age must be a whole number from 1 to 3650."
    WScript.Quit 2
End If

' =========================
' ファイルシステムオブジェクト初期化ブロック
' =========================
' 詳細設定: CreateObjectでFileSystemObjectを生成し、パス解決、存在確認、読込、書込、コピー、移動、削除を行います。

Set fso = CreateObject("Scripting.FileSystemObject")
If Not fso.FolderExists(folderPath) Then
    WScript.Echo "Folder does not exist or is unavailable."
    WScript.Quit 1
End If
Set folder = fso.GetFolder(folderPath)
cutoff = DateAdd("d", -ageDays, Now)
oldCount = 0
oldBytes = 0
For Each fileItem In folder.Files
    If fileItem.DateLastModified < cutoff Then
        oldCount = oldCount + 1
        oldBytes = oldBytes + fileItem.Size
    End If
Next
WScript.Echo "Files older than " & ageDays & " days: " & oldCount
WScript.Echo "Total bytes: " & oldBytes
WScript.Echo "Preflight only; no files were compressed or deleted."

' 処理解説: 数字以外の入力を除外してから整数へ変換し、指定範囲に収まるか判定します。

Function ParseDays(text, value)
    Dim i
    Dim character
    ParseDays = False
    If Len(text) = 0 Or Len(text) > 4 Then Exit Function
    For i = 1 To Len(text)
        character = Mid(text, i, 1)
        If InStr(1, "0123456789", character, vbBinaryCompare) = 0 Then Exit Function
    Next
    value = CLng(text)
    ParseDays = (value >= 1 And value <= 3650)
End Function
