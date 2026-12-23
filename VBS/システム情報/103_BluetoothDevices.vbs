' ファイル概要: 検出済みBluetooth PnPデバイス（ペアリング状態ではありません）。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 103_BluetoothDevices.vbs
' 実行結果: 検出済みBluetooth PnPデバイス（ペアリング状態ではありません）処理の結果やエラーをコンソールに表示します。

Option Explicit

Dim service
Dim records
Dim record
Dim fieldName
Dim fieldValue
Dim arrayItem
Dim joinedValue
Set service = GetObject("winmgmts:\\.\root\cimv2")
' 処理解説: WMIの Win32_PnPEntity を照会し、Name, Status, PNPDeviceID を取得します。
Set records = service.ExecQuery("SELECT Name, Status, PNPDeviceID FROM Win32_PnPEntity WHERE PNPClass = 'Bluetooth'")
If records.Count = 0 Then
    WScript.Echo "No data returned for: Bluetoothデバイス一覧"
    WScript.Quit 0
End If
For Each record In records
    WScript.Echo "---"
    For Each fieldName In Array("Name", "Status", "PNPDeviceID")
        fieldValue = record.Properties_.Item(fieldName).Value
        ' 処理解説: 取得値がNULLまたは配列の場合を分け、表示できる文字列に整えます。
        If IsNull(fieldValue) Then
            WScript.Echo fieldName & ": (not reported)"
        ElseIf IsArray(fieldValue) Then
            joinedValue = ""
            For Each arrayItem In fieldValue
                If Len(joinedValue) > 0 Then joinedValue = joinedValue & ", "
                joinedValue = joinedValue & CStr(arrayItem)
            Next
            WScript.Echo fieldName & ": " & joinedValue
        Else
            WScript.Echo fieldName & ": " & CStr(fieldValue)
        End If
    Next
Next
