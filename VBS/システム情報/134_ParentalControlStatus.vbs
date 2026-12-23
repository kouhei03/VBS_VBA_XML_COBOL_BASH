' ファイル概要: ペアレンタルコントロール設定有無。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 134_ParentalControlStatus.vbs
' 実行結果: ペアレンタルコントロール設定有無処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim registry
Dim result
Dim names
Dim keyName

' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。

Set registry = GetObject("winmgmts:{impersonationLevel=impersonate}!\\.\root\default:StdRegProv")
For Each keyName In Array("SOFTWARE\Microsoft\Parental Controls", "SOFTWARE\Policies\Microsoft\Windows\ParentalControls")
    ' 処理解説: 指定キーの直下のサブキーを列挙します。再帰的な走査ではありません。
    result = registry.EnumKey(&H80000002, keyName, names)
    If result = 0 Then
        WScript.Echo keyName & ": key present"
    ElseIf result = 2 Then
        WScript.Echo keyName & ": not present"
    Else
        WScript.Echo keyName & ": WMI code=" & result
    End If
Next
