' ファイル概要: ファイアウォールルールのプロトコルとポートを検証する（追加なし）。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 196_FirewallRuleAddPreview.vbs <name> <TCP|UDP> <port 1-65535>
'   <>は必須引数、[]は省略可能な引数を示します。値を置き換えて入力してください。
' 実行結果: ファイアウォールルールのプロトコルとポートを検証する（追加なし）処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim ruleName
Dim protocol
Dim port
' 処理解説: 必要な引数の数が合わない場合、使い方を表示して終了します。
If WScript.Arguments.Count <> 3 Then
    WScript.Echo "Usage: cscript //nologo 196_FirewallRuleAddPreview.vbs <name> <TCP|UDP> <port 1-65535>"
    WScript.Quit 2
End If
ruleName = WScript.Arguments(0)
protocol = UCase(WScript.Arguments(1))
If Len(ruleName) = 0 Or Len(ruleName) > 128 Then
    WScript.Echo "Rule name length is invalid."
    WScript.Quit 2
End If
If protocol <> "TCP" And protocol <> "UDP" Then
    WScript.Echo "Protocol must be TCP or UDP."
    WScript.Quit 2
End If
If Not ParsePort(WScript.Arguments(2), port) Then
    WScript.Echo "Port must be an integer from 1 to 65535."
    WScript.Quit 2
End If
WScript.Echo "READ-ONLY firewall preview; no rule was created."
WScript.Echo "Rule name: " & ruleName
WScript.Echo "Protocol/port: " & protocol & "/" & port
WScript.Echo "Direction, scope, profile, and business approval still require review."

' 処理解説: 数字以外の入力を除外してから整数へ変換し、指定範囲に収まるか判定します。

Function ParsePort(text, value)
    Dim i
    Dim character
    ParsePort = False
    If Len(text) = 0 Or Len(text) > 5 Then Exit Function
    For i = 1 To Len(text)
        character = Mid(text, i, 1)
        If InStr(1, "0123456789", character, vbBinaryCompare) = 0 Then Exit Function
    Next
    value = CLng(text)
    ParsePort = (value >= 1 And value <= 65535)
End Function
