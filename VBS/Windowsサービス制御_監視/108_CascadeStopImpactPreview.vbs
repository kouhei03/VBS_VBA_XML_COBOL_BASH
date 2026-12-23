' ファイル概要: 停止時に影響を受けるサービスの状態プレビュー（停止なし）。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 108_CascadeStopImpactPreview.vbs <service-name>
'   <>は必須引数、[]は省略可能な引数を示します。値を置き換えて入力してください。
' 実行結果: 停止時に影響を受けるサービスの状態プレビュー（停止なし）処理の結果やエラーをコンソールに表示します。

' 停止した場合に影響を受け得る依存サービスを表示します。停止は行いません。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: この処理で使用するオブジェクト、引数、集計結果、パス等の型をVBScriptの実行前に明示します。

Dim serviceName
Dim validator
Dim service
Dim relations
Dim relation
Dim services
Dim item
Dim marker
Dim found
Dim stateText
' 処理解説: 必要な引数の数が合わない場合、使い方を表示して終了します。
If WScript.Arguments.Count <> 1 Then
    WScript.Echo "Usage: cscript //nologo 108_CascadeStopImpactPreview.vbs <service-name>"
    WScript.Quit 2
End If
serviceName = Trim(WScript.Arguments(0))
Set validator = New RegExp
' 処理解説: 引数に許可する文字を限定して名前を検証します。
validator.Pattern = "^[A-Za-z0-9_.-]+$"
If Not validator.Test(serviceName) Then
    WScript.Echo "Invalid service name."
    WScript.Quit 2
End If

' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続してローカルコンピューターのサービス情報を取得します。変更操作が必要な場合は、対象クラスと権限に注意します。

Set service = GetObject("winmgmts:\\.\root\cimv2")
' 処理解説: WMIの Win32_DependentService を照会し、Antecedent, Dependent を取得します。
Set relations = service.ExecQuery("SELECT Antecedent, Dependent FROM Win32_DependentService")
' 処理解説: WMIの Win32_Service を照会し、Name, State を取得します。
Set services = service.ExecQuery("SELECT Name, State FROM Win32_Service")
marker = "Name=""" & serviceName & """"
found = False

' =========================
' 照会結果反復ブロック
' =========================
' 詳細設定: 照会またはコレクションで取得した各要素を順番に処理し、表示、判定、集計、またはファイル出力を行います。

For Each relation In relations
    If InStr(1, relation.Antecedent, marker, vbTextCompare) > 0 Then
        stateText = "Unknown"

        ' =========================
        ' 照会結果反復ブロック
        ' =========================
        ' 詳細設定: 照会またはコレクションで取得した各要素を順番に処理し、表示、判定、集計、またはファイル出力を行います。

        For Each item In services
            If InStr(1, relation.Dependent, "Name=""" & item.Name & """", vbTextCompare) > 0 Then stateText = item.State
        Next
        WScript.Echo relation.Dependent & vbTab & stateText
        found = True
    End If
Next
If Not found Then WScript.Echo "No dependent services found."
