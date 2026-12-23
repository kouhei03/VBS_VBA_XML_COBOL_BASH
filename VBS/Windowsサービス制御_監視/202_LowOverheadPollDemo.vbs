' ファイル概要: 低頻度・回数限定のサービス照会。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 202_LowOverheadPollDemo.vbs
' 実行結果: 低頻度・回数限定のサービス照会処理の結果やエラーをコンソールに表示します。

' 指定間隔で限定回数だけサービス数を照会し、簡単な低頻度ポーリング例を示します。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: この処理で使用するオブジェクト、引数、集計結果、パス等の型をVBScriptの実行前に明示します。
Dim service
Dim services
Dim sample
' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続してローカルコンピューターのサービス情報を取得します。変更操作が必要な場合は、対象クラスと権限に注意します。
Set service = GetObject("winmgmts:\\.\root\cimv2")
For sample = 1 To 3
    ' 処理解説: WMIの Win32_Service を照会し、Name を取得します。
    Set services = service.ExecQuery("SELECT Name FROM Win32_Service")
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得情報、エラー内容をコンソールへ整形して出力します。文字列連結時は改行やタブを適切に使います。
    WScript.Echo CStr(Now) & vbTab & "Sample=" & sample & vbTab & "Services=" & services.Count
    ' 処理解説: 次の処理まで指定されたミリ秒だけ待機します。
    If sample < 3 Then WScript.Sleep 10000
Next
