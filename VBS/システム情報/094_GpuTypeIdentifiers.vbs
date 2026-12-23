' ファイル概要: 統合/外部GPU識別用情報。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 094_GpuTypeIdentifiers.vbs
' 実行結果: 統合/外部GPU識別用情報処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim service
Dim adapters
Dim adapter
Dim identity
Dim classification

' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。

Set service = GetObject("winmgmts:\\.\root\cimv2")
' 処理解説: WMIの Win32_VideoController を照会し、Name, AdapterCompatibility, VideoProcessor, PNPDeviceID を取得します。
Set adapters = service.ExecQuery("SELECT Name, AdapterCompatibility, VideoProcessor, PNPDeviceID FROM Win32_VideoController")
For Each adapter In adapters
    identity = LCase(SafeText(adapter.Name) & " " & SafeText(adapter.AdapterCompatibility) & " " & SafeText(adapter.VideoProcessor))
    If InStr(identity, "intel") > 0 Or InStr(identity, "uhd graphics") > 0 Or InStr(identity, "iris") > 0 Then
        classification = "Likely integrated (heuristic)"
    ElseIf InStr(identity, "nvidia") > 0 Or InStr(identity, "geforce") > 0 Or InStr(identity, "radeon") > 0 Then
        classification = "Likely discrete (heuristic; some Radeon GPUs are integrated)"
    Else
        classification = "Unknown; inspect device documentation"
    End If
    WScript.Echo SafeText(adapter.Name) & " / " & SafeText(adapter.AdapterCompatibility)
    WScript.Echo "Classification: " & classification
    WScript.Echo "PNPDeviceID=" & SafeText(adapter.PNPDeviceID)
Next

Function SafeText(value)
    If IsNull(value) Then
        SafeText = ""
    Else
        SafeText = CStr(value)
    End If
End Function
