' ファイル概要: TPM搭載/有効状態。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 126_TpmStatus.vbs
' 実行結果: TPM搭載/有効状態処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim service
Dim records
Dim record
Dim fieldName
Dim fieldValue
Dim arrayItem
Dim joinedValue

' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。

Set service = GetObject("winmgmts:\\.\root\cimv2\Security\MicrosoftTpm")
' 処理解説: WMIの Win32_Tpm を照会し、SpecVersion, IsEnabled_InitialValue, IsActivated_InitialValue, ManufacturerIdTxt を取得します。
Set records = service.ExecQuery("SELECT SpecVersion, IsEnabled_InitialValue, IsActivated_InitialValue, ManufacturerIdTxt FROM Win32_Tpm")
If records.Count = 0 Then
    WScript.Echo "No data returned for: TPM搭載/有効状態"
    WScript.Quit 0
End If
For Each record In records
    WScript.Echo "---"
    For Each fieldName In Array("SpecVersion", "IsEnabled_InitialValue", "IsActivated_InitialValue", "ManufacturerIdTxt")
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
