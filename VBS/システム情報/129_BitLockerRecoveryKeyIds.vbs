' ファイル概要: BitLocker回復キーID。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 129_BitLockerRecoveryKeyIds.vbs
' 実行結果: BitLocker回復キーID処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。
Dim shell
Dim process
Dim line
Dim commandLine
Set shell = CreateObject("WScript.Shell")
commandLine = "powershell.exe -NoProfile -NonInteractive -Command " & Chr(34) & "Get-BitLockerVolume | ForEach-Object { $mount = $_.MountPoint; foreach ($kp in $_.KeyProtector) { if ($kp.KeyProtectorType -eq 'RecoveryPassword') { [pscustomobject]@{ MountPoint = $mount; KeyProtectorId = $kp.KeyProtectorId } } } } | Format-Table -AutoSize" & Chr(34)
' 処理解説: 外部プロセスを起動し、出力ストリームと終了コードを取得できるオブジェクトを受け取ります。
Set process = shell.Exec(commandLine)
' =========================
' 繰り返し・ポーリングブロック
' =========================
' 詳細設定: 終了条件、待機間隔、最大試行回数、タイムアウト値を確認し、状態変化を安全に監視します。
Do While Not process.StdOut.AtEndOfStream
    line = process.StdOut.ReadLine
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
    WScript.Echo line
Loop
' =========================
' 繰り返し・ポーリングブロック
' =========================
' 詳細設定: 終了条件、待機間隔、最大試行回数、タイムアウト値を確認し、状態変化を安全に監視します。
Do While Not process.StdErr.AtEndOfStream
    line = process.StdErr.ReadLine
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
    WScript.Echo "ERROR: " & line
Loop
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 正常終了または検証失敗時の終了コードを設定し、呼び出し元へ処理結果を伝えてスクリプトを停止します。
If process.ExitCode <> 0 Then WScript.Quit process.ExitCode
