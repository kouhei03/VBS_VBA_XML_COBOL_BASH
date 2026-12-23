' ファイル概要: サービスグループ情報の一覧。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 123_ServiceGroupInventory.vbs
' 実行結果: サービスグループ情報の一覧処理の結果やエラーをコンソールに表示します。

' サービスごとのServiceGroupレジストリ値を読み取ります。レジストリは変更しません。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: この処理で使用するオブジェクト、引数、集計結果、パス等の型をVBScriptの実行前に明示します。
Dim service
Dim services
Dim item
Dim shell
Dim registryPath
Dim groupName
' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続してローカルコンピューターのサービス情報を取得します。変更操作が必要な場合は、対象クラスと権限に注意します。
Set service = GetObject("winmgmts:\\.\root\cimv2")
' 処理解説: WMIの Win32_Service を照会し、Name, DisplayName, State を取得します。
Set services = service.ExecQuery("SELECT Name, DisplayName, State FROM Win32_Service")
Set shell = CreateObject("WScript.Shell")
' =========================
' 照会結果反復ブロック
' =========================
' 詳細設定: 照会またはコレクションで取得した各要素を順番に処理し、表示、判定、集計、またはファイル出力を行います。
For Each item In services
    registryPath = "HKLM\SYSTEM\CurrentControlSet\Services\" & item.Name & "\Group"
    On Error Resume Next
    ' 処理解説: レジストリの現在値を読み取ります。設定値は変更しません。
    groupName = shell.RegRead(registryPath)
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 事前条件、ファイルやサービスの存在状態、取得値を判定し、該当時と非該当時の処理を分岐します。
    If Err.Number <> 0 Then
        groupName = "(not set or unreadable)"
        Err.Clear
    End If
    On Error GoTo 0
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得情報、エラー内容をコンソールへ整形して出力します。文字列連結時は改行やタブを適切に使います。
    WScript.Echo item.Name & vbTab & item.DisplayName & vbTab & groupName & vbTab & item.State
Next
