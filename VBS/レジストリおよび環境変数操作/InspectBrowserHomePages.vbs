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
For Each item In Array("IE", "Edge")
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
    If result = 0 Then
        WScript.Echo item & " " & valueName & "=" & value
    Else
        WScript.Echo item & " homepage value unavailable; WMI return code: " & result
    End If
Next
