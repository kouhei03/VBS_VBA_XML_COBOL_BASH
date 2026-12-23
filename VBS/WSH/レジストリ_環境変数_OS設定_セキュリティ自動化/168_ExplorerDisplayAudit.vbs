' ファイル概要: Explorerの隠しファイル・拡張子表示設定を読み取ります。設定変更はしません。
' 実行方法: cscript //nologo 168_ExplorerDisplayAudit.vbs
' 実行結果: 隠しファイル・拡張子表示設定確認。処理結果や状態はコンソールに表示されます。
' 処理解説: レジストリ値を読み取り、値または読み取りエラーを表示します。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。
Dim shell
Dim path
Dim names
Dim name
Dim value
Set shell = CreateObject("WScript.Shell")
path = "HKEY_CURRENT_USER\Software\Microsoft\Windows\CurrentVersion\Explorer\Advanced\"
names = Array("Hidden", "HideFileExt", "ShowSuperHidden")
' =========================
' コレクション反復ブロック
' =========================
' 詳細設定: 取得したコレクションの各要素を順番に処理し、表示、判定、集計、または出力を行います。
For Each name In names
    On Error Resume Next
    ' 処理: 対象のレジストリ値を読み取ります。
    value = shell.RegRead(path & name)
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
    If Err.Number = 0 Then
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
        WScript.Echo name & "=" & value
    Else
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
        WScript.Echo name & "=(not set)"
    End If
    Err.Clear
    On Error GoTo 0
Next
