' ファイル概要: ローカルセキュリティの集計をHTMLに出力する。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo CreateSecurityAuditSummary.vbs <new-html-path>
'   <>は必須引数、[]は省略可能な引数を示します。値を置き換えて入力してください。
' 実行結果: ローカルアカウント・プロファイル・共有の集計を新規HTMLファイルに保存し、処理結果を表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。
Dim service
Dim users
Dim profiles
Dim shares
Dim user
Dim profile
Dim share
Dim userCount
Dim disabledCount
Dim lockedCount
Dim profileCount
Dim shareCount
Dim fileSystem
Dim outputPath
Dim reportHtml
Dim reportFile

' 処理解説: 必要な引数の数が合わない場合、使い方を表示して終了します。
If WScript.Arguments.Count <> 1 Then
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
    WScript.Echo "Usage: cscript //nologo CreateSecurityAuditSummary.vbs <new-html-path>"
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 正常終了または検証失敗時の終了コードを設定し、呼び出し元へ処理結果を伝えてスクリプトを停止します。
    WScript.Quit 2
End If
outputPath = WScript.Arguments(0)
' =========================
' ファイルシステムオブジェクト初期化ブロック
' =========================
' 詳細設定: CreateObjectでFileSystemObjectを生成し、パス解決、存在確認、読込、書込、コピー、移動、削除を行います。
Set fileSystem = CreateObject("Scripting.FileSystemObject")
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
If fileSystem.FileExists(outputPath) Then
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
    WScript.Echo "Output file already exists; refusing to overwrite: " & outputPath
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 正常終了または検証失敗時の終了コードを設定し、呼び出し元へ処理結果を伝えてスクリプトを停止します。
    WScript.Quit 2
End If

' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。
Set service = GetObject("winmgmts:\\.\root\cimv2")
' 処理解説: WMIの Win32_UserAccount を照会し、Disabled, Lockout を取得します。
Set users = service.ExecQuery( _
    "SELECT Disabled, Lockout FROM Win32_UserAccount WHERE LocalAccount=True")
' 処理解説: WMIの Win32_UserProfile を照会し、SID を取得します。
Set profiles = service.ExecQuery( _
    "SELECT SID FROM Win32_UserProfile WHERE Special=False")
' 処理解説: WMIの Win32_Share を照会し、Name を取得します。
Set shares = service.ExecQuery("SELECT Name FROM Win32_Share")

userCount = 0
disabledCount = 0
lockedCount = 0
' =========================
' コレクション反復ブロック
' =========================
' 詳細設定: 取得したコレクションの各要素を順番に処理し、表示、判定、集計、または出力を行います。
For Each user In users
    userCount = userCount + 1
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
    If user.Disabled Then disabledCount = disabledCount + 1
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
    If user.Lockout Then lockedCount = lockedCount + 1
Next
profileCount = 0
' =========================
' コレクション反復ブロック
' =========================
' 詳細設定: 取得したコレクションの各要素を順番に処理し、表示、判定、集計、または出力を行います。
For Each profile In profiles
    profileCount = profileCount + 1
Next
shareCount = 0
' =========================
' コレクション反復ブロック
' =========================
' 詳細設定: 取得したコレクションの各要素を順番に処理し、表示、判定、集計、または出力を行います。
For Each share In shares
    shareCount = shareCount + 1
Next

reportHtml = "<!doctype html>" & vbCrLf & _
    "<html><head><meta charset=""utf-8""><title>Local Security Summary</title></head><body>" & vbCrLf & _
    "<h1>Local Security Inventory Summary</h1>" & vbCrLf & _
    "<p>Generated: " & ServerTime() & "</p>" & vbCrLf & _
    "<ul><li>Local user accounts: " & userCount & "</li>" & _
    "<li>Disabled accounts: " & disabledCount & "</li>" & _
    "<li>Locked accounts: " & lockedCount & "</li>" & _
    "<li>Non-special user profiles: " & profileCount & "</li>" & _
    "<li>Local shares: " & shareCount & "</li></ul>" & vbCrLf & _
    "<p>Summary counts only; no names, paths, credentials, or ACL entries are included.</p>" & _
    "</body></html>"

On Error Resume Next
' 処理解説: 上書き引数をFalseにして、新しい出力ファイルのみを作成します。
Set reportFile = fileSystem.CreateTextFile(outputPath, False, True)
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
If Err.Number <> 0 Then
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
    WScript.Echo "Could not create report: " & Err.Description
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 正常終了または検証失敗時の終了コードを設定し、呼び出し元へ処理結果を伝えてスクリプトを停止します。
    WScript.Quit 1
End If
On Error GoTo 0
reportFile.Write reportHtml
reportFile.Close
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
WScript.Echo "Summary report written to: " & outputPath

' =========================
' 関数・プロシージャブロック
' =========================
' 詳細設定: 処理を再利用可能な単位に分離し、引数と戻り値、副作用の範囲を明確にします。
Function ServerTime()
    ServerTime = CStr(Now)
End Function
