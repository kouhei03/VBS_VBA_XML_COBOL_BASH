' ファイル概要: サービスの状態と開始方法をCSVに出力する。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo ExportServiceInventory.vbs <new-csv-path>
'   <>は必須引数、[]は省略可能な引数を示します。値を置き換えて入力してください。
' 実行結果: サービス一覧のCSVファイルを新規作成し、処理結果を表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: この処理で使用するオブジェクト、引数、集計結果、パス等の型をVBScriptの実行前に明示します。

Dim service
Dim services
Dim item
Dim fileSystem
Dim outputPath
Dim outputFile
' 処理解説: 必要な引数の数が合わない場合、使い方を表示して終了します。
If WScript.Arguments.Count <> 1 Then
    WScript.Echo "Usage: cscript //nologo ExportServiceInventory.vbs <new-csv-path>"
    WScript.Quit 2
End If
outputPath = WScript.Arguments(0)

' =========================
' ファイルシステムオブジェクト初期化ブロック
' =========================
' 詳細設定: CreateObjectでFileSystemObjectを生成し、存在確認、パス解決、読み書き、コピー、移動、削除を行います。

Set fileSystem = CreateObject("Scripting.FileSystemObject")
If fileSystem.FileExists(outputPath) Then
    WScript.Echo "Output file already exists; refusing to overwrite: " & outputPath
    WScript.Quit 2
End If

' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続してローカルコンピューターのサービス情報を取得します。変更操作が必要な場合は、対象クラスと権限に注意します。

Set service = GetObject("winmgmts:\\.\root\cimv2")
' 処理解説: WMIの Win32_Service を照会し、Name, DisplayName, State, StartMode を取得します。
Set services = service.ExecQuery( _
    "SELECT Name, DisplayName, State, StartMode FROM Win32_Service")
On Error Resume Next
' 処理解説: 上書き引数をFalseにして、新しい出力ファイルのみを作成します。
Set outputFile = fileSystem.CreateTextFile(outputPath, False, True)
If Err.Number <> 0 Then
    WScript.Echo "Could not create CSV file: " & Err.Description
    WScript.Quit 1
End If
On Error GoTo 0

outputFile.WriteLine """Name"",""DisplayName"",""State"",""StartMode"""

' =========================
' 照会結果反復ブロック
' =========================
' 詳細設定: 照会またはコレクションで取得した各要素を順番に処理し、表示、判定、集計、またはファイル出力を行います。

For Each item In services
    outputFile.WriteLine Csv(item.Name) & "," & Csv(item.DisplayName) & "," & _
        Csv(item.State) & "," & Csv(item.StartMode)
Next
outputFile.Close
WScript.Echo "Service inventory written to: " & outputPath

' 処理解説: CSVの値を引用符で囲み、値中の引用符を二重化します。

Function Csv(value)
    If IsNull(value) Or IsEmpty(value) Then value = ""
    Csv = """" & Replace(CStr(value), """", """""") & """"
End Function
