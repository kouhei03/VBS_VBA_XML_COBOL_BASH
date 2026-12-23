' ファイル概要: ローカルコンピューター名を取得する。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo GetComputerName.vbs
' 実行結果: ローカルコンピューター名を取得する処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim network
' 処理解説: WScript.Networkからローカルコンピューター名を取得します。
Set network = CreateObject("WScript.Network")
WScript.Echo "Computer name: " & network.ComputerName
