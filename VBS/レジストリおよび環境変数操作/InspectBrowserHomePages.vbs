' ファイル概要: IEとEdgeのホームページ設定を確認する。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo InspectBrowserHomePages.vbs
' 実行結果: IEとEdgeのホームページ設定を確認する処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。
Dim registry
Dim result
Dim value
Dim item
Dim subKey
Dim valueName
' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。
Set registry = GetObject("winmgmts:{impersonationLevel=impersonate}!\\.\root\default:StdRegProv")
' =========================
' コレクション反復ブロック
' =========================
' 詳細設定: 取得したコレクションの各要素を順番に処理し、表示、判定、集計、または出力を行います。
For Each item In Array("IE", "Edge")
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
    If item = "IE" Then
        subKey = "Software\Microsoft\Internet Explorer\Main"
        valueName = "Start Page"
        ' 処理解説: 指定した型のレジストリ値をStdRegProvから取得します。
        result = registry.GetStringValue(&H80000001, subKey, valueName, value)
    Else
        subKey = "SOFTWARE\Policies\Microsoft\Edge"
        valueName = "HomepageLocation"
        result = registry.GetStringValue(&H80000002, subKey, valueName, value)
    End If
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
    If result = 0 Then
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
        WScript.Echo item & " " & valueName & "=" & value
    Else
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
        WScript.Echo item & " homepage value unavailable; WMI return code: " & result
    End If
Next
