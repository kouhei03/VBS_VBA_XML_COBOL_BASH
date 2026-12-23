' ファイル概要: 許可リストとサービス名の読み取り専用比較。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 169_ServiceAllowlistAudit.vbs <allowlist-file>
'   <>は必須引数、[]は省略可能な引数を示します。値を置き換えて入力してください。
' 実行結果: 許可リストとサービス名の読み取り専用比較処理の結果やエラーをコンソールに表示します。

' 外部許可リストとローカルサービス名を比較し、不一致を表示します。削除や無効化はしません。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: この処理で使用するオブジェクト、引数、集計結果、パス等の型をVBScriptの実行前に明示します。
Dim fso
Dim inputFile
Dim allowed
Dim service
Dim services
Dim item
Dim path
Dim lineText
Dim found
Dim allowedName
' 処理解説: 必要な引数の数が合わない場合、使い方を表示して終了します。
If WScript.Arguments.Count <> 1 Then
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得情報、エラー内容をコンソールへ整形して出力します。文字列連結時は改行やタブを適切に使います。
    WScript.Echo "Usage: cscript //nologo 169_ServiceAllowlistAudit.vbs <allowlist-file>"
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 処理不能または検証失敗時の終了コードと、呼び出し元へ伝えるメッセージを設定してスクリプトを停止します。
    WScript.Quit 2
End If
path = WScript.Arguments(0)
' =========================
' ファイルシステムオブジェクト初期化ブロック
' =========================
' 詳細設定: CreateObjectでFileSystemObjectを生成し、存在確認、パス解決、読み書き、コピー、移動、削除を行います。
Set fso = CreateObject("Scripting.FileSystemObject")
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 事前条件、ファイルやサービスの存在状態、取得値を判定し、該当時と非該当時の処理を分岐します。
If Not fso.FileExists(path) Then
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得情報、エラー内容をコンソールへ整形して出力します。文字列連結時は改行やタブを適切に使います。
    WScript.Echo "Allowlist file not found: " & path
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 処理不能または検証失敗時の終了コードと、呼び出し元へ伝えるメッセージを設定してスクリプトを停止します。
    WScript.Quit 2
End If
Set allowed = CreateObject("Scripting.Dictionary")
allowed.CompareMode = 1
' =========================
' テキスト入力ファイル設定ブロック
' =========================
' 詳細設定: OpenTextFileの読取モード、ファイル不存在時の作成可否、文字コード設定を確認してファイルを開きます。
Set inputFile = fso.OpenTextFile(path, 1, False)
' =========================
' 待機・ポーリングブロック
' =========================
' 詳細設定: 状態変化を一定間隔で繰り返し確認します。終了条件、上限、間隔、タイムアウト値を確認して無限ループを防ぎます。
Do Until inputFile.AtEndOfStream
    lineText = Trim(inputFile.ReadLine)
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 事前条件、ファイルやサービスの存在状態、取得値を判定し、該当時と非該当時の処理を分岐します。
    If Len(lineText) > 0 Then allowed(lineText) = True
Loop
inputFile.Close
' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続してローカルコンピューターのサービス情報を取得します。変更操作が必要な場合は、対象クラスと権限に注意します。
Set service = GetObject("winmgmts:\\.\root\cimv2")
' 処理解説: WMIの Win32_Service を照会し、Name, DisplayName, State を取得します。
Set services = service.ExecQuery("SELECT Name, DisplayName, State FROM Win32_Service")
' =========================
' 照会結果反復ブロック
' =========================
' 詳細設定: 照会またはコレクションで取得した各要素を順番に処理し、表示、判定、集計、またはファイル出力を行います。
For Each item In services
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 事前条件、ファイルやサービスの存在状態、取得値を判定し、該当時と非該当時の処理を分岐します。
    If Not allowed.Exists(item.Name) Then WScript.Echo "Not in allowlist: " & item.Name & vbTab & item.DisplayName & vbTab & item.State
Next
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得情報、エラー内容をコンソールへ整形して出力します。文字列連結時は改行やタブを適切に使います。
WScript.Echo "Audit completed; no service settings were changed."
