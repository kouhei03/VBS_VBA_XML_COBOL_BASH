' ファイル概要: ServicesPipeTimeout値の読み取り。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 121_ServicesPipeTimeoutStatus.vbs
' 実行結果: ServicesPipeTimeout値の読み取り処理の結果やエラーをコンソールに表示します。

' ServicesPipeTimeoutの現在値を読み取ります。レジストリ変更はしません。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: この処理で使用するオブジェクト、引数、集計結果、パス等の型をVBScriptの実行前に明示します。
Dim shell
Dim value
Dim registryPath
Set shell = CreateObject("WScript.Shell")
registryPath = "HKLM\SYSTEM\CurrentControlSet\Control\ServicesPipeTimeout"
On Error Resume Next
' 処理解説: レジストリの現在値を読み取ります。設定値は変更しません。
value = shell.RegRead(registryPath)
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 事前条件、ファイルやサービスの存在状態、取得値を判定し、該当時と非該当時の処理を分岐します。
If Err.Number <> 0 Then
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得情報、エラー内容をコンソールへ整形して出力します。文字列連結時は改行やタブを適切に使います。
    WScript.Echo "ServicesPipeTimeout is not explicitly set or cannot be read."
    Err.Clear
Else
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得情報、エラー内容をコンソールへ整形して出力します。文字列連結時は改行やタブを適切に使います。
    WScript.Echo "ServicesPipeTimeout (milliseconds)=" & value
End If
On Error GoTo 0
