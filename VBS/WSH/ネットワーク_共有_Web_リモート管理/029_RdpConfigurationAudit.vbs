' ファイル概要: RDP関連のローカル設定値を読み取ります。レジストリ・ファイアウォールは変更しません。
' 実行方法: cscript //nologo 029_RdpConfigurationAudit.vbs
' 実行結果: RDP関連レジストリとFirewall状態照会。処理結果や状態はコンソールに表示されます。
' 処理解説: WMIの照会結果を列挙し、条件に一致する情報を処理します。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。
Dim shell
Dim value
Dim keyPath
Dim profiles
Dim profile
Set shell = CreateObject("WScript.Shell")
keyPath = "HKEY_LOCAL_MACHINE\SYSTEM\CurrentControlSet\Control\Terminal Server\fDenyTSConnections"
On Error Resume Next
value = shell.RegRead(keyPath)
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
If Err.Number <> 0 Then
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
    WScript.Echo "RDP registry value unavailable: " & Err.Description
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 正常終了または検証失敗時の終了コードを設定し、呼び出し元へ処理結果を伝えてスクリプトを停止します。
    WScript.Quit 1
End If
On Error GoTo 0
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
WScript.Echo "fDenyTSConnections=" & value & " (1=deny, 0=allow)"
' 処理: WMIの照会結果を処理します。
Set profiles = GetObject("winmgmts:\\.\root\StandardCimv2").ExecQuery("SELECT Name, Enabled FROM MSFT_NetFirewallProfile")
' =========================
' コレクション反復ブロック
' =========================
' 詳細設定: 取得したコレクションの各要素を順番に処理し、表示、判定、集計、または出力を行います。
For Each profile In profiles
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
    WScript.Echo "FirewallProfile=" & profile.Name & " Enabled=" & profile.Enabled
Next
