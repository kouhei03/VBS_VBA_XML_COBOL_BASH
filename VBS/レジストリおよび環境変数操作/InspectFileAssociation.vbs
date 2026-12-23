' ファイル概要: 拡張子の既定およびユーザー選択のProgIDを確認する。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo InspectFileAssociation.vbs <.extension>
'   <>は必須引数、[]は省略可能な引数を示します。値を置き換えて入力してください。
' 実行結果: 拡張子の既定およびユーザー選択のProgIDを確認する処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim registry
Dim extension
Dim progId
Dim result
Dim hive
' 処理解説: 必要な引数の数が合わない場合、使い方を表示して終了します。
If WScript.Arguments.Count <> 1 Then
    WScript.Echo "Usage: cscript //nologo InspectFileAssociation.vbs <.extension>"
    WScript.Quit 2
End If
extension = WScript.Arguments(0)
If Left(extension, 1) <> "." Or InStr(extension, "\") > 0 Then
    WScript.Echo "Provide a single extension beginning with a period."
    WScript.Quit 2
End If

' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。

Set registry = GetObject("winmgmts:{impersonationLevel=impersonate}!\\.\root\default:StdRegProv")
' 処理解説: 指定した型のレジストリ値をStdRegProvから取得します。
result = registry.GetStringValue(&H80000000, extension, "", progId)
If result = 0 Then WScript.Echo "HKCR default ProgID=" & progId
result = registry.GetStringValue(&H80000001, "Software\Microsoft\Windows\CurrentVersion\Explorer\FileExts\" & extension & "\UserChoice", "ProgId", progId)
If result = 0 Then
    WScript.Echo "UserChoice ProgID=" & progId
Else
    WScript.Echo "UserChoice ProgID is not available; WMI return code: " & result
End If
