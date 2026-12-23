' ファイル概要: 最終起動時刻と稼働時間を取得する。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo GetUptime.vbs
' 実行結果: 最終起動時刻と稼働時間を取得する処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。
Dim service
Dim systems
Dim system
Dim dateTime
Dim bootTime
Dim elapsedMinutes
' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。
Set service = GetObject("winmgmts:\\.\root\cimv2")
' 処理解説: WMIの Win32_OperatingSystem を照会し、LastBootUpTime を取得します。
Set systems = service.ExecQuery("SELECT LastBootUpTime FROM Win32_OperatingSystem")
Set dateTime = CreateObject("WbemScripting.SWbemDateTime")

' =========================
' コレクション反復ブロック
' =========================
' 詳細設定: 取得したコレクションの各要素を順番に処理し、表示、判定、集計、または出力を行います。
For Each system In systems
    dateTime.Value = system.LastBootUpTime
    bootTime = dateTime.GetVarDate(True)
    elapsedMinutes = CLng((Now - bootTime) * 1440)
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
    WScript.Echo "Last boot: " & CStr(bootTime)
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
    WScript.Echo "Uptime: " & (elapsedMinutes \ 1440) & " days, " & _
        ((elapsedMinutes Mod 1440) \ 60) & " hours, " & _
        (elapsedMinutes Mod 60) & " minutes"
Next
