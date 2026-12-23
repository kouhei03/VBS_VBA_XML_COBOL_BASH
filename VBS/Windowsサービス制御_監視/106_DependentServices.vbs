' ファイル概要:
'   指定したサービスに依存しているサービスを列挙します。
'
' 実行方法:
'   Windowsのコマンドプロンプトで、次のコマンドを実行してください。
'   cscript //nologo 106_DependentServices.vbs <service-name>
'
'   <> は必須引数です。<service-name> は置き換えて入力してください。
'
' 実行結果:
'   依存サービスの参照またはエラーをコンソールへ表示します。

' 指定されたサービスをローカルWMIから照会します。変更操作は行いません。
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
Dim marker
Dim found

' ---------------------------------------------------------------------------
' 引数を検証
' ---------------------------------------------------------------------------

' 処理解説: 引数が1件でない場合は、使い方を表示して終了します。
If WScript.Arguments.Count <> 1 Then
    WScript.Echo "Usage: cscript //nologo 106_DependentServices.vbs <service-name>"
    WScript.Quit 2
End If

serviceName = Trim(WScript.Arguments(0))

Set validator = New RegExp
' 処理解説: 引数に許可する文字を限定してサービス名を検証します。
validator.Pattern = "^[A-Za-z0-9_.-]+$"

If Not validator.Test(serviceName) Then
    WScript.Echo "Invalid service name."
    WScript.Quit 2
End If

' ---------------------------------------------------------------------------
' 依存関係を取得
' ---------------------------------------------------------------------------

' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続してローカルコンピューターのサービス情報を取得します。変更操作が必要な場合は、対象クラスと権限に注意します。

Set service = GetObject("winmgmts:\\.\root\cimv2")

' 処理解説: Win32_DependentServiceからAntecedentとDependentを取得します。
Set relations = service.ExecQuery( _
    "SELECT Antecedent, Dependent FROM Win32_DependentService")

marker = "Name=""" & serviceName & """"
found = False

' ---------------------------------------------------------------------------
' 指定サービスをAntecedentに持つDependentを表示
' ---------------------------------------------------------------------------

' =========================
' 照会結果反復ブロック
' =========================
' 詳細設定: 照会またはコレクションで取得した各要素を順番に処理し、表示、判定、集計、またはファイル出力を行います。

For Each relation In relations
    If InStr(1, relation.Antecedent, marker, vbTextCompare) > 0 Then
        WScript.Echo "Dependent reference=" & relation.Dependent
        found = True
    End If
Next

If Not found Then
    WScript.Echo "No dependent services found (or service is not visible)."
End If
