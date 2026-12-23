' ファイル概要: 割り当て済みネットワークドライブを一覧表示する。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo ListMappedDrives.vbs
' 実行結果: 割り当て済みネットワークドライブを一覧表示する処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。
Dim network
Dim mappings
Dim index
Set network = CreateObject("WScript.Network")
Set mappings = network.EnumNetworkDrives

' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
If mappings.Count = 0 Then
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
    WScript.Echo "No network drives are mapped."
Else
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
    WScript.Echo "Drive" & vbTab & "Network path"
    ' 処理解説: EnumNetworkDrivesの結果はドライブ名とネットワークパスの対なので、2項目ずつ処理します。
    For index = 0 To mappings.Count - 1 Step 2
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
        WScript.Echo mappings.Item(index) & vbTab & mappings.Item(index + 1)
    Next
End If
