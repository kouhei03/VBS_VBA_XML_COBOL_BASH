' ファイル概要: 接続先名を検証する（ネットワーク接続なし）。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 150_RemoteLogAccessPreview.vbs <computer-name>
'   <>は必須引数、[]は省略可能な引数を示します。値を置き換えて入力してください。
' 実行結果: 接続先名を検証する（ネットワーク接続なし）処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim computerName
Dim pattern
' 処理解説: 必要な引数の数が合わない場合、使い方を表示して終了します。
If WScript.Arguments.Count <> 1 Then
    WScript.Echo "Usage: cscript //nologo 150_RemoteLogAccessPreview.vbs <computer-name>"
    WScript.Quit 2
End If
computerName = WScript.Arguments(0)
Set pattern = New RegExp
pattern.Pattern = "^[A-Za-z0-9][A-Za-z0-9.-]{0,252}$"
pattern.IgnoreCase = True
If Not pattern.Test(computerName) Then
    WScript.Echo "Computer name contains unsupported characters."
    WScript.Quit 2
End If
WScript.Echo "Target name accepted for planning: " & computerName
WScript.Echo "No network connection or remote event-log query was made."
