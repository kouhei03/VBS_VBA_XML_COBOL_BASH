' ファイル概要: 公開天気・為替サービスへ接続せず、ローカルIP設定を新規レポートに保存します。
' 実行方法: Usage: cscript //nologo 037_LocalNetworkReport.vbs <new-report-file>
' 実行結果: ローカルIP・MAC情報の新規レポート。処理結果や状態はコンソールに表示されます。
' 処理解説: WMIの照会結果を列挙し、条件に一致する情報を処理します。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim fso
Dim path
Dim output
Dim service
Dim adapters
Dim adapter
Dim item
' 引数の数を検証し、誤った呼び出しではUsageを表示して終了します。
If WScript.Arguments.Count <> 1 Then
    WScript.Echo "Usage: cscript //nologo 037_LocalNetworkReport.vbs <new-report-file>"
    WScript.Quit 2
End If

' =========================
' ファイルシステムオブジェクト初期化ブロック
' =========================
' 詳細設定: CreateObjectでFileSystemObjectを生成し、パス解決、存在確認、読込、書込、コピー、移動、削除を行います。

Set fso = CreateObject("Scripting.FileSystemObject")
path = fso.GetAbsolutePathName(WScript.Arguments(0))
If fso.FileExists(path) Then WScript.Echo "Refusing to overwrite: " & path: WScript.Quit 2
Set output = fso.CreateTextFile(path, False, True)

' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。

Set service = GetObject("winmgmts:\\.\root\cimv2")
' 処理: WMIの照会結果を処理します。
Set adapters = service.ExecQuery("SELECT Description, MACAddress, IPAddress, DefaultIPGateway FROM Win32_NetworkAdapterConfiguration WHERE IPEnabled=True")
For Each adapter In adapters
    output.WriteLine "Adapter=" & adapter.Description
    output.WriteLine "MAC=" & ScalarText(adapter.MACAddress)
    output.WriteLine "IP=" & ValuesText(adapter.IPAddress)
    output.WriteLine "Gateway=" & ValuesText(adapter.DefaultIPGateway)
Next
output.Close
WScript.Echo "Local-only report: " & path

Function ValuesText(values)
    Dim value
    Dim result
    result = ""
    If Not IsNull(values) Then
        For Each value In values
            If result <> "" Then result = result & ","
            result = result & value
        Next
    End If
    ValuesText = result
End Function

Function ScalarText(value)
    If IsNull(value) Then
        ScalarText = ""
    Else
        ScalarText = CStr(value)
    End If
End Function
