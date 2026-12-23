' ファイル概要: Edge/Chromeポリシーキーの主要な値が設定されているかだけ確認します。
' 実行方法: cscript //nologo 176_BrowserPolicyAudit.vbs
' 実行結果: Edge/Chromeポリシー設定の有無確認。処理結果や状態はコンソールに表示されます。
' 処理解説: レジストリ値を読み取り、値または読み取りエラーを表示します。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。
Dim shell
Dim roots
Dim root
Dim names
Dim name
Dim value
Dim found
Set shell = CreateObject("WScript.Shell")
roots = Array( _
    "HKEY_LOCAL_MACHINE\SOFTWARE\Policies\Microsoft\Edge\", _
    "HKEY_CURRENT_USER\SOFTWARE\Policies\Microsoft\Edge\", _
    "HKEY_LOCAL_MACHINE\SOFTWARE\Policies\Google\Chrome\", _
    "HKEY_CURRENT_USER\SOFTWARE\Policies\Google\Chrome\")
names = Array("HomepageLocation", "RestoreOnStartup", "DefaultSearchProviderEnabled")
' =========================
' コレクション反復ブロック
' =========================
' 詳細設定: 取得したコレクションの各要素を順番に処理し、表示、判定、集計、または出力を行います。
For Each root In roots
' =========================
' コレクション反復ブロック
' =========================
' 詳細設定: 取得したコレクションの各要素を順番に処理し、表示、判定、集計、または出力を行います。
    For Each name In names
        On Error Resume Next
        ' 処理: 対象のレジストリ値を読み取ります。
        value = shell.RegRead(root & name)
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
        If Err.Number = 0 Then
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
            WScript.Echo root & name & "=(configured)"
        End If
        Err.Clear
        On Error GoTo 0
    Next
Next
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
WScript.Echo "Policy values were not changed; content values are omitted."
