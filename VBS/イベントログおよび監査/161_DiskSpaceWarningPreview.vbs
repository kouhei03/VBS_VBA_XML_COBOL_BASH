' ファイル概要: ローカルディスクの空き容量をしきい値と比較する。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 161_DiskSpaceWarningPreview.vbs <free-percent-threshold 1-50>
'   <>は必須引数、[]は省略可能な引数を示します。値を置き換えて入力してください。
' 実行結果: ローカルディスクの空き容量をしきい値と比較する処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim threshold
Dim service
Dim disks
Dim disk
Dim freePercent
' 処理解説: 必要な引数の数が合わない場合、使い方を表示して終了します。
If WScript.Arguments.Count <> 1 Then
    WScript.Echo "Usage: cscript //nologo 161_DiskSpaceWarningPreview.vbs <free-percent-threshold 1-50>"
    WScript.Quit 2
End If
If Not ParsePercent(WScript.Arguments(0), threshold) Then
    WScript.Echo "Threshold must be an integer from 1 to 50."
    WScript.Quit 2
End If

' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。

Set service = GetObject("winmgmts:\\.\root\cimv2")
' 処理解説: WMIの Win32_LogicalDisk を照会し、DeviceID, Size, FreeSpace を取得します。
Set disks = service.ExecQuery( _
    "SELECT DeviceID, Size, FreeSpace FROM Win32_LogicalDisk WHERE DriveType=3")
For Each disk In disks
    If Not IsNull(disk.Size) Then
        If Not IsNull(disk.FreeSpace) Then
            If CDbl(disk.Size) > 0 Then
                freePercent = (CDbl(disk.FreeSpace) / CDbl(disk.Size)) * 100
                If freePercent < threshold Then
                    WScript.Echo "WARNING " & disk.DeviceID & " free=" & _
                        FormatNumber(freePercent, 1) & "%"
                Else
                    WScript.Echo "OK " & disk.DeviceID & " free=" & _
                        FormatNumber(freePercent, 1) & "%"
                End If
            End If
        End If
    End If
Next
WScript.Echo "Console preview only; no warning event was generated."

' 処理解説: 数字以外の入力を除外してから整数へ変換し、指定範囲に収まるか判定します。

Function ParsePercent(text, value)
    Dim i
    Dim character
    ParsePercent = False
    If Len(text) = 0 Or Len(text) > 2 Then Exit Function
    For i = 1 To Len(text)
        character = Mid(text, i, 1)
        If InStr(1, "0123456789", character, vbBinaryCompare) = 0 Then Exit Function
    Next
    value = CLng(text)
    ParsePercent = (value >= 1 And value <= 50)
End Function
