' ファイル概要: 現在のローカルIP設定を新規テキストファイルへ記録します。
' 実行方法: Usage: cscript //nologo 031_IpConfigurationSnapshot.vbs <new-snapshot-file>
' 実行結果: IP設定を新規ローカルスナップショットに保存。処理結果や状態はコンソールに表示されます。
' 処理解説: WMIの照会結果を列挙し、条件に一致する情報を処理します。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。
Dim fso
Dim outputPath
Dim output
Dim service
Dim adapters
Dim adapter
' 引数の数を検証し、誤った呼び出しではUsageを表示して終了します。
If WScript.Arguments.Count <> 1 Then
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
    WScript.Echo "Usage: cscript //nologo 031_IpConfigurationSnapshot.vbs <new-snapshot-file>"
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 正常終了または検証失敗時の終了コードを設定し、呼び出し元へ処理結果を伝えてスクリプトを停止します。
    WScript.Quit 2
End If
' =========================
' ファイルシステムオブジェクト初期化ブロック
' =========================
' 詳細設定: CreateObjectでFileSystemObjectを生成し、パス解決、存在確認、読込、書込、コピー、移動、削除を行います。
Set fso = CreateObject("Scripting.FileSystemObject")
outputPath = fso.GetAbsolutePathName(WScript.Arguments(0))
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 正常終了または検証失敗時の終了コードを設定し、呼び出し元へ処理結果を伝えてスクリプトを停止します。
If fso.FileExists(outputPath) Then WScript.Echo "Refusing to overwrite: " & outputPath: WScript.Quit 2
' =========================
' テキストファイル作成ブロック
' =========================
' 詳細設定: 出力先の上書き可否、文字コード、改行形式を確認してから新規ファイルへ書き込みます。
Set output = fso.CreateTextFile(outputPath, False, True)
' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。
Set service = GetObject("winmgmts:\\.\root\cimv2")
' 処理: WMIの照会結果を処理します。
Set adapters = service.ExecQuery("SELECT Description, IPAddress, IPSubnet, DefaultIPGateway FROM Win32_NetworkAdapterConfiguration WHERE IPEnabled=True")
' =========================
' コレクション反復ブロック
' =========================
' 詳細設定: 取得したコレクションの各要素を順番に処理し、表示、判定、集計、または出力を行います。
For Each adapter In adapters
    output.WriteLine "Adapter=" & adapter.Description
    output.WriteLine "IP=" & JoinValues(adapter.IPAddress)
    output.WriteLine "Subnet=" & JoinValues(adapter.IPSubnet)
    output.WriteLine "Gateway=" & JoinValues(adapter.DefaultIPGateway)
Next
output.Close
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
WScript.Echo "Snapshot written: " & outputPath
' =========================
' 関数・プロシージャブロック
' =========================
' 詳細設定: 処理を再利用可能な単位に分離し、引数と戻り値、副作用の範囲を明確にします。
Function JoinValues(values)
    Dim item
    Dim result
    result = ""
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
    If Not IsNull(values) Then
' =========================
' コレクション反復ブロック
' =========================
' 詳細設定: 取得したコレクションの各要素を順番に処理し、表示、判定、集計、または出力を行います。
        For Each item In values
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
            If result <> "" Then result = result & ","
            result = result & item
        Next
    End If
    JoinValues = result
End Function
