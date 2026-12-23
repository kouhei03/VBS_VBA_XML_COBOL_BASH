' ファイル概要: プロセス一覧のローカルHTML出力。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 170_ProcessDashboard.vbs <new-html-path>
'   <>は必須引数、[]は省略可能な引数を示します。値を置き換えて入力してください。
' 実行結果: プロセスの名前とPIDを新規HTMLファイルに保存し、処理結果を表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。
Dim fso
Dim service
Dim processes
Dim process
Dim report
Dim path
' 処理解説: 必要な引数の数が合わない場合、使い方を表示して終了します。
If WScript.Arguments.Count<>1 Then WScript.Echo "Usage: cscript //nologo 170_ProcessDashboard.vbs <new-html-path>": WScript.Quit 2
path=WScript.Arguments(0)
' =========================
' ファイルシステムオブジェクト初期化ブロック
' =========================
' 詳細設定: CreateObjectでFileSystemObjectを生成し、パス解決、存在確認、読込、書込、コピー、移動、削除を行います。
Set fso=CreateObject("Scripting.FileSystemObject")
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 正常終了または検証失敗時の終了コードを設定し、呼び出し元へ処理結果を伝えてスクリプトを停止します。
If fso.FileExists(path) Then WScript.Echo "Refusing to overwrite existing file.": WScript.Quit 1
' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。
Set service=GetObject("winmgmts:\\.\root\cimv2")
' 処理解説: WMIの Win32_Process を照会し、Name,ProcessId を取得します。
Set processes=service.ExecQuery("SELECT Name,ProcessId FROM Win32_Process")
' 処理解説: 上書き引数をFalseにして、新しい出力ファイルのみを作成します。
Set report=fso.CreateTextFile(path,False,True)
report.WriteLine "<!doctype html><html><head><meta charset=""utf-8""><title>Process inventory</title></head><body>"
report.WriteLine "<h1>Local process inventory</h1><p>Generated " & Html(Now) & "</p><table><tr><th>Name</th><th>PID</th></tr>"
' =========================
' コレクション反復ブロック
' =========================
' 詳細設定: 取得したコレクションの各要素を順番に処理し、表示、判定、集計、または出力を行います。
For Each process In processes
    report.WriteLine "<tr><td>" & Html(process.Name) & "</td><td>" & process.ProcessId & "</td></tr>"
Next
report.WriteLine "</table></body></html>"
report.Close
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
WScript.Echo "Dashboard written: " & path

' 処理解説: 値中のHTML特殊文字をエスケープして、データがタグとして解釈されるのを防ぎます。
Function Html(value)
    Dim text
    text=CStr(value)
    text=Replace(text,"&","&amp;")
    text=Replace(text,"<","&lt;")
    text=Replace(text,">","&gt;")
    text=Replace(text,Chr(34),"&quot;")
    Html=text
End Function
