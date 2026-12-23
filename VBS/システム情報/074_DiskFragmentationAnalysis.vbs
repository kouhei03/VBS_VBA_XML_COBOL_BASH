' ファイル概要: ディスク断片化分析。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 074_DiskFragmentationAnalysis.vbs
' 実行結果: ディスク断片化分析処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim fso
Dim shell
Dim drives
Dim drive
Dim process
Dim line
Dim found

' =========================
' ファイルシステムオブジェクト初期化ブロック
' =========================
' 詳細設定: CreateObjectでFileSystemObjectを生成し、パス解決、存在確認、読込、書込、コピー、移動、削除を行います。

Set fso = CreateObject("Scripting.FileSystemObject")
Set shell = CreateObject("WScript.Shell")
found = False
For Each drive In fso.Drives
    If drive.DriveType = 2 And drive.IsReady Then
        found = True
        WScript.Echo "Analysis: " & drive.DriveLetter & ":"
        ' 処理解説: 外部プロセスを起動し、出力ストリームと終了コードを取得できるオブジェクトを受け取ります。
        Set process = shell.Exec("defrag.exe " & drive.DriveLetter & ": /A /V")
        Do While Not process.StdOut.AtEndOfStream
            line = process.StdOut.ReadLine
            WScript.Echo line
        Loop
        Do While Not process.StdErr.AtEndOfStream
            line = process.StdErr.ReadLine
            WScript.Echo "ERROR: " & line
        Loop
        If process.ExitCode <> 0 Then WScript.Echo "defrag analysis exit code=" & process.ExitCode
    End If
Next
If Not found Then WScript.Echo "No ready fixed drives found."
