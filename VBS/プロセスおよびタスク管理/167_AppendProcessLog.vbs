' ファイル概要: プロセス数のローカルログ追記。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 167_AppendProcessLog.vbs <log-file>
'   <>は必須引数、[]は省略可能な引数を示します。値を置き換えて入力してください。
' 実行結果: プロセス数のローカルログ追記処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。
Dim fso
Dim service
Dim processes
Dim logFile
Dim path
' 処理解説: 必要な引数の数が合わない場合、使い方を表示して終了します。
If WScript.Arguments.Count<>1 Then WScript.Echo "Usage: cscript //nologo 167_AppendProcessLog.vbs <log-file>": WScript.Quit 2
path=WScript.Arguments(0)
' =========================
' ファイルシステムオブジェクト初期化ブロック
' =========================
' 詳細設定: CreateObjectでFileSystemObjectを生成し、パス解決、存在確認、読込、書込、コピー、移動、削除を行います。
Set fso=CreateObject("Scripting.FileSystemObject")
' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。
Set service=GetObject("winmgmts:\\.\root\cimv2")
' 処理解説: WMIの Win32_Process を照会し、ProcessId を取得します。
Set processes=service.ExecQuery("SELECT ProcessId FROM Win32_Process")
' =========================
' テキストファイル読込ブロック
' =========================
' 詳細設定: 読取モード、ファイル不存在時の作成可否、文字コードを確認してTextStreamを開きます。
Set logFile=fso.OpenTextFile(path,8,True)
logFile.WriteLine Now & ",process-count=" & processes.Count
logFile.Close
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
WScript.Echo "A local summary line was appended."
