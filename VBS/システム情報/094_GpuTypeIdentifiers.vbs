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
' =========================
' コレクション反復ブロック
' =========================
' 詳細設定: 取得したコレクションの各要素を順番に処理し、表示、判定、集計、または出力を行います。
For Each adapter In adapters
    identity = LCase(SafeText(adapter.Name) & " " & SafeText(adapter.AdapterCompatibility) & " " & SafeText(adapter.VideoProcessor))
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
    If InStr(identity, "intel") > 0 Or InStr(identity, "uhd graphics") > 0 Or InStr(identity, "iris") > 0 Then
        classification = "Likely integrated (heuristic)"
    ElseIf InStr(identity, "nvidia") > 0 Or InStr(identity, "geforce") > 0 Or InStr(identity, "radeon") > 0 Then
        classification = "Likely discrete (heuristic; some Radeon GPUs are integrated)"
    Else
        classification = "Unknown; inspect device documentation"
    End If
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
    WScript.Echo SafeText(adapter.Name) & " / " & SafeText(adapter.AdapterCompatibility)
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
    WScript.Echo "Classification: " & classification
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
    WScript.Echo "PNPDeviceID=" & SafeText(adapter.PNPDeviceID)
Next

' =========================
' 関数・プロシージャブロック
' =========================
' 詳細設定: 処理を再利用可能な単位に分離し、引数と戻り値、副作用の範囲を明確にします。
Function SafeText(value)
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
    If IsNull(value) Then
        SafeText = ""
    Else
        SafeText = CStr(value)
    End If
End Function
