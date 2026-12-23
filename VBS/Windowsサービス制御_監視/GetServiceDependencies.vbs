' ファイル概要: サービス間の依存関係を列挙する。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo GetServiceDependencies.vbs
' 実行結果: サービス間の依存関係を列挙する処理の結果やエラーをコンソールに表示します。

Option Explicit

Dim service
Dim relations
Dim relation
Set service = GetObject("winmgmts:\\.\root\cimv2")
' 処理解説: WMIの Win32_DependentService を照会し、Antecedent, Dependent を取得します。
Set relations = service.ExecQuery( _
    "SELECT Antecedent, Dependent FROM Win32_DependentService")

WScript.Echo "Required service reference" & vbTab & _
    "Dependent service reference"
For Each relation In relations
    WScript.Echo relation.Antecedent & vbTab & relation.Dependent
Next
