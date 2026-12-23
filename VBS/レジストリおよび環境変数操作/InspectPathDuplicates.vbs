' ファイル概要: 現在のプロセスPATHの重複を確認する。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo InspectPathDuplicates.vbs
' 実行結果: 現在のプロセスPATHの重複を確認する処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。
Dim shell
Dim pathValue
Dim entries
Dim seen
Dim entry
Dim normalized
Dim foundDuplicate
Set shell = CreateObject("WScript.Shell")
' 処理解説: 環境変数は現在のプロセスのスコープを参照します。
pathValue = shell.Environment("PROCESS")("PATH")
Set seen = CreateObject("Scripting.Dictionary")
' 処理解説: 辞書のキーは大文字・小文字を区別せず照合します。
seen.CompareMode = vbTextCompare
foundDuplicate = False
entries = Split(pathValue, ";")
' =========================
' コレクション反復ブロック
' =========================
' 詳細設定: 取得したコレクションの各要素を順番に処理し、表示、判定、集計、または出力を行います。
For Each entry In entries
    normalized = Trim(entry)
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
    If Len(normalized) > 0 Then
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
        If seen.Exists(normalized) Then
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
            WScript.Echo "Duplicate PATH entry: " & normalized
            foundDuplicate = True
        Else
            seen.Add normalized, True
        End If
    End If
Next
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
If Not foundDuplicate Then WScript.Echo "No duplicate entries found in the current process PATH."
