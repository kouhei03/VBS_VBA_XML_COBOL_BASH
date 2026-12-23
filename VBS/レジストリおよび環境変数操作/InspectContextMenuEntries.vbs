' ファイル概要: シェルのコンテキストメニュー登録キーを列挙する。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo InspectContextMenuEntries.vbs
' 実行結果: シェルのコンテキストメニュー登録キーを列挙する処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim registry
Dim result
Dim names
Dim subKey
Dim item
Dim child

' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。

Set registry = GetObject("winmgmts:{impersonationLevel=impersonate}!\\.\root\default:StdRegProv")
For Each item In Array("*\shell", "Directory\shell", "Directory\Background\shell")
    ' 処理解説: 指定キーの直下のサブキーを列挙します。再帰的な走査ではありません。
    result = registry.EnumKey(&H80000000, item, names)
    WScript.Echo "HKCR\" & item
    If result = 0 And IsArray(names) Then
        For Each child In names
            WScript.Echo "  " & child
        Next
    Else
        WScript.Echo "  No entries returned; WMI code " & result
    End If
Next
