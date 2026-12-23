' ファイル概要: プロセス許可リスト照合のみ。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 136_AuditProcessAllowlist.vbs <allowlist-file>
'   <>は必須引数、[]は省略可能な引数を示します。値を置き換えて入力してください。
' 実行結果: プロセス許可リスト照合のみ処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。
Dim fso
Dim allowFile
Dim allowed
Dim line
Dim service
Dim processes
Dim process
Dim found
' 処理解説: 必要な引数の数が合わない場合、使い方を表示して終了します。
If WScript.Arguments.Count <> 1 Then WScript.Echo "Usage: cscript //nologo 136_AuditProcessAllowlist.vbs <allowlist-file>": WScript.Quit 2
' =========================
' ファイルシステムオブジェクト初期化ブロック
' =========================
' 詳細設定: CreateObjectでFileSystemObjectを生成し、パス解決、存在確認、読込、書込、コピー、移動、削除を行います。
Set fso = CreateObject("Scripting.FileSystemObject")
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 正常終了または検証失敗時の終了コードを設定し、呼び出し元へ処理結果を伝えてスクリプトを停止します。
If Not fso.FileExists(WScript.Arguments(0)) Then WScript.Echo "Allowlist file not found.": WScript.Quit 1
Set allowed = CreateObject("Scripting.Dictionary")
' 処理解説: 辞書のキーは大文字・小文字を区別せず照合します。
allowed.CompareMode = vbTextCompare
' =========================
' テキストファイル読込ブロック
' =========================
' 詳細設定: 読取モード、ファイル不存在時の作成可否、文字コードを確認してTextStreamを開きます。
Set allowFile = fso.OpenTextFile(WScript.Arguments(0),1,False)
' =========================
' 繰り返し・ポーリングブロック
' =========================
' 詳細設定: 終了条件、待機間隔、最大試行回数、タイムアウト値を確認し、状態変化を安全に監視します。
Do Until allowFile.AtEndOfStream
    line = Trim(allowFile.ReadLine)
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
    If Len(line)>0 Then allowed(line)=True
Loop
allowFile.Close
' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。
Set service = GetObject("winmgmts:\\.\root\cimv2")
' 処理解説: WMIの Win32_Process を照会し、Name,ProcessId を取得します。
Set processes = service.ExecQuery("SELECT Name,ProcessId FROM Win32_Process")
' =========================
' コレクション反復ブロック
' =========================
' 詳細設定: 取得したコレクションの各要素を順番に処理し、表示、判定、集計、または出力を行います。
For Each process In processes
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
    If Not allowed.Exists(process.Name) Then WScript.Echo "Not in allowlist: " & process.Name & " PID=" & process.ProcessId
Next
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
WScript.Echo "Audit only; no process was blocked."
