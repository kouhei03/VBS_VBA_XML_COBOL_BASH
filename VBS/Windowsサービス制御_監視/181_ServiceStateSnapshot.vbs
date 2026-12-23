' ファイル概要: 新規CSVへのサービス状態スナップショット。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 181_ServiceStateSnapshot.vbs <new-csv-path>
'   <>は必須引数、[]は省略可能な引数を示します。値を置き換えて入力してください。
' 実行結果: サービス状態のCSVファイルを新規作成し、処理結果を表示します。

' ローカル全サービスの状態を、新規CSVファイルへ一度だけ出力します。既存ファイルは上書きしません。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: この処理で使用するオブジェクト、引数、集計結果、パス等の型をVBScriptの実行前に明示します。

Dim fso
Dim path
Dim file
Dim service
Dim services
Dim item
' 処理解説: 必要な引数の数が合わない場合、使い方を表示して終了します。
If WScript.Arguments.Count <> 1 Then
    WScript.Echo "Usage: cscript //nologo 181_ServiceStateSnapshot.vbs <new-csv-path>"
    WScript.Quit 2
End If
path = WScript.Arguments(0)

' =========================
' ファイルシステムオブジェクト初期化ブロック
' =========================
' 詳細設定: CreateObjectでFileSystemObjectを生成し、存在確認、パス解決、読み書き、コピー、移動、削除を行います。

Set fso = CreateObject("Scripting.FileSystemObject")
If fso.FileExists(path) Then
    WScript.Echo "Refusing to overwrite: " & path
    WScript.Quit 2
End If

' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続してローカルコンピューターのサービス情報を取得します。変更操作が必要な場合は、対象クラスと権限に注意します。

Set service = GetObject("winmgmts:\\.\root\cimv2")
' 処理解説: WMIの Win32_Service を照会し、Name, DisplayName, State, StartMode, StartName, ExitCode を取得します。
Set services = service.ExecQuery("SELECT Name, DisplayName, State, StartMode, StartName, ExitCode FROM Win32_Service")
' 処理解説: 上書き引数をFalseにして、新しい出力ファイルのみを作成します。
Set file = fso.CreateTextFile(path, False, True)
file.WriteLine "Name,DisplayName,State,StartMode,StartName,ExitCode"

' =========================
' 照会結果反復ブロック
' =========================
' 詳細設定: 照会またはコレクションで取得した各要素を順番に処理し、表示、判定、集計、またはファイル出力を行います。

For Each item In services
    file.WriteLine Csv(item.Name) & "," & Csv(item.DisplayName) & "," & Csv(item.State) & "," & Csv(item.StartMode) & "," & Csv(item.StartName) & "," & Csv(item.ExitCode)
Next
file.Close
WScript.Echo "Snapshot written: " & path
' 処理解説: CSVの値を引用符で囲み、値中の引用符を二重化します。

Function Csv(value)
    If IsNull(value) Or IsEmpty(value) Then value = ""
    Csv = """" & Replace(CStr(value), """", """""") & """"
End Function
