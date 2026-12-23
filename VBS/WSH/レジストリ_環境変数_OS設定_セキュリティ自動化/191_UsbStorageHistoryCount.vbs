' ファイル概要: USBSTOR配下のデバイスキー件数だけを数えます。デバイス識別子は表示しません。
' 実行方法: cscript //nologo 191_UsbStorageHistoryCount.vbs
' 実行結果: USBSTOR履歴キー件数（識別子非表示）。処理結果や状態はコンソールに表示されます。
' 処理解説: Windowsの状態または固定データを確認し、結果を表示します。
Option Explicit

Const HKEY_LOCAL_MACHINE = &H80000002
' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。
Dim registry
Dim result
Dim inputParams
Dim outputParams
Dim names
Dim count
' 処理: USBSTOR履歴キー件数（識別子非表示）。
Set registry = GetObject("winmgmts:\\.\root\default:StdRegProv")
Set inputParams = registry.Methods_("EnumKey").InParameters.SpawnInstance_()
inputParams.hDefKey = HKEY_LOCAL_MACHINE
inputParams.sSubKeyName = "SYSTEM\CurrentControlSet\Enum\USBSTOR"
Set outputParams = registry.ExecMethod_("EnumKey", inputParams)
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
If outputParams.ReturnValue <> 0 Then
    ' 取得した値または処理状態をコンソールへ表示します。
    WScript.Echo "USBSTOR key is absent or inaccessible."
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 正常終了または検証失敗時の終了コードを設定し、呼び出し元へ処理結果を伝えてスクリプトを停止します。
    WScript.Quit 1
End If
count = 0
names = outputParams.sNames
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
If Not IsNull(names) Then
    On Error Resume Next
    count = UBound(names) - LBound(names) + 1
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
    If Err.Number <> 0 Then count = 0: Err.Clear
    On Error GoTo 0
End If
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
WScript.Echo "USBSTOR device-class key count=" & count & " (identifiers omitted)."
