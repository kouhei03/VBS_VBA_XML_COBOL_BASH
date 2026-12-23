' ファイル概要: クラウド転送は行わず、ローカルファイルのSHA-256マニフェストを新規作成します。
' 実行方法: Usage: cscript //nologo 042_LocalTransferChecksum.vbs <paths-list.txt> <new-manifest.txt>
' 実行結果: ローカルファイルのチェックサム一覧作成。処理結果や状態はコンソールに表示されます。
' 処理解説: 外部コマンドの標準出力・標準エラーを読み取って結果を処理します。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim fso
Dim inputPath
Dim outputPath
Dim inputFile
Dim output
Dim path
Dim shell
Dim runner
Dim line
Dim hash
' 引数の数を検証し、誤った呼び出しではUsageを表示して終了します。
If WScript.Arguments.Count <> 2 Then
    WScript.Echo "Usage: cscript //nologo 042_LocalTransferChecksum.vbs <paths-list.txt> <new-manifest.txt>"
    WScript.Quit 2
End If

' =========================
' ファイルシステムオブジェクト初期化ブロック
' =========================
' 詳細設定: CreateObjectでFileSystemObjectを生成し、パス解決、存在確認、読込、書込、コピー、移動、削除を行います。

Set fso = CreateObject("Scripting.FileSystemObject")
inputPath = fso.GetAbsolutePathName(WScript.Arguments(0))
outputPath = fso.GetAbsolutePathName(WScript.Arguments(1))
If Not fso.FileExists(inputPath) Or fso.FileExists(outputPath) Then WScript.Quit 2
Set inputFile = fso.OpenTextFile(inputPath, 1, False, -2)
Set output = fso.CreateTextFile(outputPath, False, True)
Set shell = CreateObject("WScript.Shell")
Do Until inputFile.AtEndOfStream
    path = Trim(inputFile.ReadLine)
    If path <> "" Then
        If Not fso.FileExists(path) Then
            inputFile.Close
            output.Close
            fso.DeleteFile outputPath, True
            WScript.Echo "File not found: " & path
            WScript.Quit 1
        End If
        ' 処理: 外部コマンドの出力を読み取ります。
        Set runner = shell.Exec("certutil.exe -hashfile """ & fso.GetAbsolutePathName(path) & """ SHA256")
        hash = ""
        Do While Not runner.StdOut.AtEndOfStream
            line = Trim(runner.StdOut.ReadLine)
            If Len(line) = 64 And InStr(1, line, " ", 1) = 0 Then hash = line
        Loop
        If runner.ExitCode <> 0 Or hash = "" Then
            inputFile.Close
            output.Close
            fso.DeleteFile outputPath, True
            WScript.Echo "Could not compute hash for: " & path
            WScript.Quit 1
        End If
        output.WriteLine hash & vbTab & fso.GetAbsolutePathName(path) & vbTab & fso.GetFile(path).Size
    End If
Loop
inputFile.Close
output.Close
WScript.Echo "Local-only manifest created: " & outputPath
