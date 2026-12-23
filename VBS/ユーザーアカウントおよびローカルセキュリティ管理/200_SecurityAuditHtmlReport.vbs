' ファイル概要: ローカルセキュリティの集計結果を新規HTMLファイルに出力する。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 200_SecurityAuditHtmlReport.vbs <new-local-html-path>
'   <>は必須引数、[]は省略可能な引数を示します。値を置き換えて入力してください。
' 実行結果: ユーザー・グループ・共有・プロファイルの集計を新規HTMLファイルに保存し、作成結果を表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim outputPath
Dim fso
Dim service
Dim users
Dim groups
Dim shares
Dim profiles
Dim item
Dim userCount
Dim disabledCount
Dim groupCount
Dim shareCount
Dim profileCount
Dim html
Dim report
' 処理解説: 必要な引数の数が合わない場合、使い方を表示して終了します。
If WScript.Arguments.Count <> 1 Then
    WScript.Echo "Usage: cscript //nologo 200_SecurityAuditHtmlReport.vbs <new-local-html-path>"
    WScript.Quit 2
End If
outputPath = WScript.Arguments(0)
If Left(outputPath, 2) = "\\" Then
    WScript.Echo "UNC output paths are not allowed; choose a local destination."
    WScript.Quit 2
End If

' =========================
' ファイルシステムオブジェクト初期化ブロック
' =========================
' 詳細設定: CreateObjectでFileSystemObjectを生成し、パス解決、存在確認、読込、書込、コピー、移動、削除を行います。

Set fso = CreateObject("Scripting.FileSystemObject")
If fso.FileExists(outputPath) Or fso.FolderExists(outputPath) Then
    WScript.Echo "Output path already exists; refusing to overwrite."
    WScript.Quit 2
End If

' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。

Set service = GetObject("winmgmts:\\.\root\cimv2")
' 処理解説: WMIの Win32_UserAccount を照会し、Disabled を取得します。
Set users = service.ExecQuery( _
    "SELECT Disabled FROM Win32_UserAccount WHERE LocalAccount=True")
' 処理解説: WMIの Win32_Group を照会し、Name を取得します。
Set groups = service.ExecQuery( _
    "SELECT Name FROM Win32_Group WHERE LocalAccount=True")
' 処理解説: WMIの Win32_Share を照会し、Name を取得します。
Set shares = service.ExecQuery("SELECT Name FROM Win32_Share")
' 処理解説: WMIの Win32_UserProfile を照会し、SID を取得します。
Set profiles = service.ExecQuery( _
    "SELECT SID FROM Win32_UserProfile WHERE Special=False")
userCount = 0
disabledCount = 0
For Each item In users
    userCount = userCount + 1
    If item.Disabled Then disabledCount = disabledCount + 1
Next
groupCount = 0
For Each item In groups
    groupCount = groupCount + 1
Next
shareCount = 0
For Each item In shares
    shareCount = shareCount + 1
Next
profileCount = 0
For Each item In profiles
    profileCount = profileCount + 1
Next

html = "<!doctype html><html><head><meta charset=""utf-8"">" & _
    "<title>Local Security Audit</title></head><body>" & _
    "<h1>Local Security Audit Summary</h1><p>Generated: " & _
    ServerTime() & "</p><ul><li>Local users: " & userCount & _
    "</li><li>Disabled users: " & disabledCount & _
    "</li><li>Local groups: " & groupCount & _
    "</li><li>Shares: " & shareCount & _
    "</li><li>Non-special profiles: " & profileCount & _
    "</li></ul><p>Counts only; no names, paths, credentials, or ACLs included.</p></body></html>"
On Error Resume Next
' 処理解説: 上書き引数をFalseにして、新しい出力ファイルのみを作成します。
Set report = fso.CreateTextFile(outputPath, False, True)
If Err.Number <> 0 Then
    WScript.Echo "Could not create report: " & Err.Description
    WScript.Quit 1
End If
On Error GoTo 0
report.Write html
report.Close
WScript.Echo "Local summary report created: " & outputPath

Function ServerTime()
    ServerTime = CStr(Now)
End Function
