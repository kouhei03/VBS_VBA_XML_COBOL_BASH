' ファイル概要: AutoLogon関連設定を監査します。DefaultPasswordなどの秘密値は読み取りません。
' 実行方法: cscript //nologo 157_AutoLogonAudit.vbs
' 実行結果: 自動ログオン状態確認（パスワード値は非読取）。処理結果や状態はコンソールに表示されます。
' 処理解説: レジストリ値を読み取り、値または読み取りエラーを表示します。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。
Dim shell
Dim root
Dim enabled
Dim userName
Dim passwordPresent
Set shell = CreateObject("WScript.Shell")
root = "HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Winlogon\"
On Error Resume Next
' 処理: 対象のレジストリ値を読み取ります。
enabled = shell.RegRead(root & "AutoAdminLogon")
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
If Err.Number <> 0 Then enabled = "(not set)": Err.Clear
userName = shell.RegRead(root & "DefaultUserName")
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
If Err.Number <> 0 Then userName = "(not set)": Err.Clear
shell.RegRead root & "DefaultPassword"
passwordPresent = (Err.Number = 0)
Err.Clear
On Error GoTo 0
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
WScript.Echo "AutoAdminLogon=" & enabled
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
WScript.Echo "DefaultUserName=" & userName
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
WScript.Echo "DefaultPasswordPresent=" & passwordPresent & " (value not read)"
