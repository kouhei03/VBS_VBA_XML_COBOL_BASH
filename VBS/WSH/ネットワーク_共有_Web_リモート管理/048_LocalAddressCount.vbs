' ファイル概要: ローカルNICに割り当てられているIPv4アドレス数を集計します（ネットワーク走査なし）。
' 実行方法: cscript //nologo 048_LocalAddressCount.vbs
' 実行結果: ローカルNICのIPv4アドレス数集計（ホスト走査なし）。処理結果や状態はコンソールに表示されます。
' 処理解説: WMIの照会結果を列挙し、条件に一致する情報を処理します。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim service
Dim adapters
Dim adapter
Dim address
Dim count

' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。

Set service = GetObject("winmgmts:\\.\root\cimv2")
' 処理: WMIの照会結果を処理します。
Set adapters = service.ExecQuery("SELECT Description, IPAddress FROM Win32_NetworkAdapterConfiguration WHERE IPEnabled=True")
count = 0
For Each adapter In adapters
    If Not IsNull(adapter.IPAddress) Then
        For Each address In adapter.IPAddress
            If InStr(address, ":") = 0 And Left(address, 4) <> "169." Then
                count = count + 1
                WScript.Echo address & vbTab & adapter.Description
            End If
        Next
    End If
Next
WScript.Echo "LocalIPv4AddressCount=" & count & " (not a subnet host count)."
