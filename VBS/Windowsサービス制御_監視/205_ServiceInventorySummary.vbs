' ファイル概要: 状態・スタートアップ種別の集計。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 205_ServiceInventorySummary.vbs
' 実行結果: 状態・スタートアップ種別の集計処理の結果やエラーをコンソールに表示します。

' ローカルサービスの状態・スタートアップ種別の件数を集計します。構成変更はしません。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: この処理で使用するオブジェクト、引数、集計結果、パス等の型をVBScriptの実行前に明示します。
Dim service
Dim services
Dim item
Dim runningCount
Dim stoppedCount
Dim otherCount
Dim autoCount
Dim manualCount
Dim disabledCount
' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続してローカルコンピューターのサービス情報を取得します。変更操作が必要な場合は、対象クラスと権限に注意します。
Set service = GetObject("winmgmts:\\.\root\cimv2")
' 処理解説: WMIの Win32_Service を照会し、State, StartMode を取得します。
Set services = service.ExecQuery("SELECT State, StartMode FROM Win32_Service")
runningCount = 0
stoppedCount = 0
otherCount = 0
autoCount = 0
manualCount = 0
disabledCount = 0
' =========================
' 照会結果反復ブロック
' =========================
' 詳細設定: 照会またはコレクションで取得した各要素を順番に処理し、表示、判定、集計、またはファイル出力を行います。
For Each item In services
    Select Case LCase(CStr(item.State))
        Case "running": runningCount = runningCount + 1
        Case "stopped": stoppedCount = stoppedCount + 1
        Case Else: otherCount = otherCount + 1
    End Select
    Select Case LCase(CStr(item.StartMode))
        Case "auto": autoCount = autoCount + 1
        Case "manual": manualCount = manualCount + 1
        Case "disabled": disabledCount = disabledCount + 1
    End Select
Next
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得情報、エラー内容をコンソールへ整形して出力します。文字列連結時は改行やタブを適切に使います。
WScript.Echo "Running=" & runningCount & " Stopped=" & stoppedCount & " Other=" & otherCount
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得情報、エラー内容をコンソールへ整形して出力します。文字列連結時は改行やタブを適切に使います。
WScript.Echo "Automatic=" & autoCount & " Manual=" & manualCount & " Disabled=" & disabledCount
