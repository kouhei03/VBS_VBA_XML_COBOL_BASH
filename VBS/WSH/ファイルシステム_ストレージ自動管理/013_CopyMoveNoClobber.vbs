' ファイル概要: コピー／移動時に同名ファイルを避け、未使用の番号付き名前を選びます。
' 実行方法: Usage: cscript //nologo 013_CopyMoveNoClobber.vbs <file> <destination-folder> <copy|move> [APPLY]
' 実行結果: 衝突を避けるコピー／移動。処理結果や状態はコンソールに表示されます。
' 処理解説: FileSystemObjectで対象パスを確認し、ファイルやフォルダーを処理します。
' 補足: 操作はAPPLY指定時だけ実行します。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim fso
Dim source
Dim destination
Dim action
Dim mode
Dim file
Dim newPath
Dim i
Dim ext
Dim stem
' 引数の数を検証し、誤った呼び出しではUsageを表示して終了します。
If WScript.Arguments.Count < 3 Or WScript.Arguments.Count > 4 Then
    WScript.Echo "Usage: cscript //nologo 013_CopyMoveNoClobber.vbs <file> <destination-folder> <copy|move> [APPLY]"
    WScript.Quit 2
End If

' =========================
' ファイルシステムオブジェクト初期化ブロック
' =========================
' 詳細設定: CreateObjectでFileSystemObjectを生成し、パス解決、存在確認、読込、書込、コピー、移動、削除を行います。

Set fso = CreateObject("Scripting.FileSystemObject")
source = fso.GetAbsolutePathName(WScript.Arguments(0))
destination = fso.GetAbsolutePathName(WScript.Arguments(1))
action = LCase(WScript.Arguments(2))
mode = ""
If WScript.Arguments.Count = 4 Then mode = UCase(WScript.Arguments(3))
If Not fso.FileExists(source) Or (action <> "copy" And action <> "move") Or (mode <> "" And mode <> "APPLY") Then WScript.Quit 2
If Not fso.FolderExists(destination) Then
    If mode = "APPLY" Then fso.CreateFolder destination
    If mode <> "APPLY" Then WScript.Echo "Destination folder would be created: " & destination
End If
stem = fso.GetBaseName(source)
ext = fso.GetExtensionName(source)
newPath = fso.BuildPath(destination, fso.GetFileName(source))
i = 1
Do While fso.FileExists(newPath)
    If ext = "" Then
        newPath = fso.BuildPath(destination, stem & "_" & i)
    Else
        newPath = fso.BuildPath(destination, stem & "_" & i & "." & ext)
    End If
    i = i + 1
Loop
WScript.Echo action & ": " & source & " -> " & newPath
If mode = "APPLY" Then
    ' 処理: 対象をコピーします。
    If action = "copy" Then fso.CopyFile source, newPath, False
    If action = "move" Then fso.MoveFile source, newPath
Else
    WScript.Echo "Preview only; append APPLY to proceed."
End If
