' ファイル概要: イベントのソース名・ID・メッセージ長を検証する（書き込みなし）。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 144_CustomEventWritePreview.vbs <source-name> <event-id> <message>
'   <>は必須引数、[]は省略可能な引数を示します。値を置き換えて入力してください。
' 実行結果: イベントのソース名・ID・メッセージ長を検証する（書き込みなし）処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim sourceName
Dim eventId
Dim messageText
' 処理解説: 必要な引数の数が合わない場合、使い方を表示して終了します。
If WScript.Arguments.Count <> 3 Then
    WScript.Echo "Usage: cscript //nologo 144_CustomEventWritePreview.vbs <source-name> <event-id> <message>"
    WScript.Quit 2
End If
sourceName = WScript.Arguments(0)
messageText = WScript.Arguments(2)
If Len(sourceName) = 0 Or Len(sourceName) > 128 Then
    WScript.Echo "Source name must contain 1-128 characters."
    WScript.Quit 2
End If
If Not ParseEventId(WScript.Arguments(1), eventId) Then
    WScript.Echo "Event ID must be an integer from 0 to 65535."
    WScript.Quit 2
End If
If Len(messageText) > 2048 Then
    WScript.Echo "Message is too long (maximum 2048 characters)."
    WScript.Quit 2
End If

WScript.Echo "READ-ONLY PREVIEW; no event was written."
WScript.Echo "Source name: " & sourceName
WScript.Echo "Event ID: " & eventId
WScript.Echo "Message length: " & Len(messageText)

' 処理解説: 数字以外の入力を除外してから整数へ変換し、指定範囲に収まるか判定します。

Function ParseEventId(text, value)
    Dim i
    Dim character
    ParseEventId = False
    If Len(text) = 0 Or Len(text) > 5 Then Exit Function
    For i = 1 To Len(text)
        character = Mid(text, i, 1)
        If InStr(1, "0123456789", character, vbBinaryCompare) = 0 Then Exit Function
    Next
    value = CLng(text)
    ParseEventId = (value >= 0 And value <= 65535)
End Function
