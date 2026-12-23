' ファイル概要: 指定アプリの現在のバージョンと署名照会対象パスを表示します。更新は開始しません。
' 実行方法: Usage: cscript //nologo 068_UpdatePreflightAudit.vbs <application-file>
' 実行結果: バージョン・更新日時の事前確認（更新なし）。処理結果や状態はコンソールに表示されます。
' 処理解説: FileSystemObjectで対象パスを確認し、ファイルやフォルダーを処理します。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim fso
Dim path
Dim file
' 引数の数を検証し、誤った呼び出しではUsageを表示して終了します。
If WScript.Arguments.Count <> 1 Then
    WScript.Echo "Usage: cscript //nologo 068_UpdatePreflightAudit.vbs <application-file>"
    WScript.Quit 2
End If
' 処理: バージョン・更新日時の事前確認（更新なし）。
Set fso = CreateObject("Scripting.FileSystemObject")
path = fso.GetAbsolutePathName(WScript.Arguments(0))
If Not fso.FileExists(path) Then WScript.Quit 2
Set file = fso.GetFile(path)
WScript.Echo "Path=" & path
WScript.Echo "Version=" & fso.GetFileVersion(path)
WScript.Echo "LastModified=" & file.DateLastModified
WScript.Echo "Preflight only; no installer was launched."
