' ファイル概要: 現在のローカルIP設定を新規テキストファイルへ記録します。
' 実行方法: Usage: cscript //nologo 031_IpConfigurationSnapshot.vbs <new-snapshot-file>
' 実行結果: IP設定を新規ローカルスナップショットに保存。処理結果や状態はコンソールに表示されます。
' 処理解説: WMIの照会結果を列挙し、条件に一致する情報を処理します。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim fso
Dim outputPath
Dim output
Dim service
Dim adapters
Dim adapter
' 引数の数を検証し、誤った呼び出しではUsageを表示して終了します。
If WScript.Arguments.Count <> 1 Then
    WScript.Echo "Usage: cscript //nologo 031_IpConfigurationSnapshot.vbs <new-snapshot-file>"
    WScript.Quit 2
End If

' =========================
' ファイルシステムオブジェクト初期化ブロック
' =========================
' 詳細設定: CreateObjectでFileSystemObjectを生成し、パス解決、存在確認、読込、書込、コピー、移動、削除を行います。

Set fso = CreateObject("Scripting.FileSystemObject")
outputPath = fso.GetAbsolutePathName(WScript.Arguments(0))
If fso.FileExists(outputPath) Then WScript.Echo "Refusing to overwrite: " & outputPath: WScript.Quit 2
Set output = fso.CreateTextFile(outputPath, False, True)

' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。

Set service = GetObject("winmgmts:\\.\root\cimv2")
' 処理: WMIの照会結果を処理します。
Set adapters = service.ExecQuery("SELECT Description, IPAddress, IPSubnet, DefaultIPGateway FROM Win32_NetworkAdapterConfiguration WHERE IPEnabled=True")
For Each adapter In adapters
    output.WriteLine "Adapter=" & adapter.Description
    output.WriteLine "IP=" & JoinValues(adapter.IPAddress)
    output.WriteLine "Subnet=" & JoinValues(adapter.IPSubnet)
    output.WriteLine "Gateway=" & JoinValues(adapter.DefaultIPGateway)
Next
output.Close
WScript.Echo "Snapshot written: " & outputPath

Function JoinValues(values)
    Dim item
    Dim result
    result = ""
    If Not IsNull(values) Then
        For Each item In values
            If result <> "" Then result = result & ","
            result = result & item
        Next
    End If
    JoinValues = result
End Function
