' ファイル概要: PATH/TEMP/USERPROFILEのみを過去スナップショットと比較します。値そのものは表示しません。
' 実行方法: Usage: cscript //nologo 186_SafeEnvironmentSnapshotCompare.vbs <snapshot.txt>
' 実行結果: PATH/TEMP/USERPROFILEのスナップショット比較。処理結果や状態はコンソールに表示されます。
' 処理解説: FileSystemObjectで対象パスを確認し、ファイルやフォルダーを処理します。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim fso
Dim path
Dim file
Dim previous
Dim shell
Dim env
Dim names
Dim name
Dim currentValue
Dim changed
' 引数の数を検証し、誤った呼び出しではUsageを表示して終了します。
If WScript.Arguments.Count <> 1 Then
    WScript.Echo "Usage: cscript //nologo 186_SafeEnvironmentSnapshotCompare.vbs <snapshot.txt>"
    WScript.Quit 2
End If

' =========================
' ファイルシステムオブジェクト初期化ブロック
' =========================
' 詳細設定: CreateObjectでFileSystemObjectを生成し、パス解決、存在確認、読込、書込、コピー、移動、削除を行います。

Set fso = CreateObject("Scripting.FileSystemObject")
path = fso.GetAbsolutePathName(WScript.Arguments(0))
If Not fso.FileExists(path) Then WScript.Quit 2
Set previous = CreateObject("Scripting.Dictionary")
previous.CompareMode = 1
Set file = fso.OpenTextFile(path, 1, False, -2)
Do Until file.AtEndOfStream
    ParseSnapshotLine file.ReadLine, previous
Loop
file.Close
Set shell = CreateObject("WScript.Shell")
Set env = shell.Environment("PROCESS")
names = Array("PATH", "TEMP", "USERPROFILE")
' 処理: 対象の一覧を1件ずつ処理します。
For Each name In names
    currentValue = env(name)
    changed = (Not previous.Exists(name))
    If Not changed Then changed = (StrComp(previous(name), currentValue, 0) <> 0)
    If changed Then WScript.Echo name & " changed or missing from snapshot."
Next

Sub ParseSnapshotLine(line, dictionary)
    Dim separator
    Dim key
    separator = InStr(line, "=")
    If separator > 1 Then
        key = UCase(Left(line, separator - 1))
        If key = "PATH" Or key = "TEMP" Or key = "USERPROFILE" Then
            dictionary(key) = Mid(line, separator + 1)
        End If
    End If
End Sub
