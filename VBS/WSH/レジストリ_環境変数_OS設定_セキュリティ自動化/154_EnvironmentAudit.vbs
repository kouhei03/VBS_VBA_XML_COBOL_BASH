' ファイル概要: ユーザー、システム、プロセス環境変数を表示します。設定変更はしません。
' 実行方法: cscript //nologo 154_EnvironmentAudit.vbs
' 実行結果: USER/SYSTEM/PROCESS環境変数の監査（秘密名をマスク）。処理結果や状態はコンソールに表示されます。
' 処理解説: WScript.Shellから環境変数を取得し、内容を確認します。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。
Dim shell
Dim processEnv
Dim userEnv
Dim systemEnv
Dim item
Set shell = CreateObject("WScript.Shell")
Set processEnv = shell.Environment("PROCESS")
Set userEnv = shell.Environment("USER")
Set systemEnv = shell.Environment("SYSTEM")
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
WScript.Echo "=== USER ==="
' 処理: 対象の一覧を1件ずつ処理します。
For Each item In userEnv
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
    WScript.Echo RedactSensitive(item)
Next
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
WScript.Echo "=== SYSTEM ==="
' =========================
' コレクション反復ブロック
' =========================
' 詳細設定: 取得したコレクションの各要素を順番に処理し、表示、判定、集計、または出力を行います。
For Each item In systemEnv
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
    WScript.Echo RedactSensitive(item)
Next
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
WScript.Echo "=== PROCESS ==="
' =========================
' コレクション反復ブロック
' =========================
' 詳細設定: 取得したコレクションの各要素を順番に処理し、表示、判定、集計、または出力を行います。
For Each item In processEnv
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
    WScript.Echo RedactSensitive(item)
Next
' =========================
' 関数・プロシージャブロック
' =========================
' 詳細設定: 処理を再利用可能な単位に分離し、引数と戻り値、副作用の範囲を明確にします。
Function RedactSensitive(entry)
    Dim separator
    Dim name
    separator = InStr(entry, "=")
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
    If separator < 2 Then
        RedactSensitive = "(unrecognized environment entry)"
        Exit Function
    End If
    name = Left(entry, separator - 1)
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
    If InStr(1, name, "PASSWORD", 1) > 0 Or InStr(1, name, "SECRET", 1) > 0 Or _
        InStr(1, name, "TOKEN", 1) > 0 Or InStr(1, name, "CREDENTIAL", 1) > 0 Or _
        InStr(1, name, "API_KEY", 1) > 0 Then
        RedactSensitive = name & "=(redacted)"
    Else
        RedactSensitive = entry
    End If
End Function
