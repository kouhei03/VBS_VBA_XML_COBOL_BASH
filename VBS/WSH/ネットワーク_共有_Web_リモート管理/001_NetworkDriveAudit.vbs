' ファイル概要: 現在割り当てられているネットワークドライブを表示します。接続・切断はしません。
' 実行方法: cscript //nologo 001_NetworkDriveAudit.vbs
' 実行結果: 現在のネットワークドライブ一覧（接続変更なし）。処理結果や状態はコンソールに表示されます。
' 処理解説: Windowsまたはネットワークの状態を確認し、結果を表示します。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。
Dim network
Dim drives
Dim i
' 処理: 現在のネットワークドライブ一覧（接続変更なし）。
Set network = CreateObject("WScript.Network")
Set drives = network.EnumNetworkDrives
For i = 0 To drives.Count - 1 Step 2
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
    WScript.Echo drives.Item(i) & vbTab & drives.Item(i + 1)
Next
