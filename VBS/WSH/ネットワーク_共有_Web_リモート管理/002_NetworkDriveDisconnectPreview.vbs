' ファイル概要: 指定したドライブ文字が接続されているかだけ確認します。切断は行いません。
' 実行方法: Usage: cscript //nologo 002_NetworkDriveDisconnectPreview.vbs <drive-letter>
' 実行結果: 指定ドライブの接続状態確認（切断なし）。処理結果や状態はコンソールに表示されます。
' 処理解説: スクリプト引数を使って対象を特定し、検証後に処理します。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。
Dim letter
Dim network
Dim drives
Dim i
Dim found
' 引数の数を検証し、誤った呼び出しではUsageを表示して終了します。
If WScript.Arguments.Count <> 1 Then
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
    WScript.Echo "Usage: cscript //nologo 002_NetworkDriveDisconnectPreview.vbs <drive-letter>"
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 正常終了または検証失敗時の終了コードを設定し、呼び出し元へ処理結果を伝えてスクリプトを停止します。
    WScript.Quit 2
End If
' 処理: 指定ドライブの接続状態確認（切断なし）。
letter = UCase(Replace(WScript.Arguments(0), ":", "")) & ":"
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 正常終了または検証失敗時の終了コードを設定し、呼び出し元へ処理結果を伝えてスクリプトを停止します。
If Len(letter) <> 2 Or Not (Left(letter, 1) >= "A" And Left(letter, 1) <= "Z") Then WScript.Quit 2
Set network = CreateObject("WScript.Network")
Set drives = network.EnumNetworkDrives
found = False
For i = 0 To drives.Count - 1 Step 2
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
    If UCase(drives.Item(i)) = letter Then
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
        WScript.Echo "Connected: " & letter & " -> " & drives.Item(i + 1)
        found = True
    End If
Next
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
If Not found Then WScript.Echo "No network mapping found for " & letter
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
WScript.Echo "Preview only; no connection was removed."
