' ファイル概要: CPU負荷が下がるまでの期限付き待機。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 169_WaitForCpuBelowThreshold.vbs <threshold-0-100> <timeout-1-300>
'   <>は必須引数、[]は省略可能な引数を示します。値を置き換えて入力してください。
' 実行結果: CPU負荷が下がるまでの期限付き待機処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。
Dim service
Dim counters
Dim counter
Dim threshold
Dim timeoutSeconds
Dim elapsed
Dim cpu
Dim found
' 処理解説: 必要な引数の数が合わない場合、使い方を表示して終了します。
If WScript.Arguments.Count<>2 Then WScript.Echo "Usage: cscript //nologo 169_WaitForCpuBelowThreshold.vbs <threshold-0-100> <timeout-1-300>": WScript.Quit 2
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 正常終了または検証失敗時の終了コードを設定し、呼び出し元へ処理結果を伝えてスクリプトを停止します。
If Not IsNumeric(WScript.Arguments(0)) Or Not IsNumeric(WScript.Arguments(1)) Then WScript.Echo "Both arguments must be numeric.": WScript.Quit 2
threshold=CDbl(WScript.Arguments(0))
timeoutSeconds=CLng(WScript.Arguments(1))
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 正常終了または検証失敗時の終了コードを設定し、呼び出し元へ処理結果を伝えてスクリプトを停止します。
If threshold<0 Or threshold>100 Or timeoutSeconds<1 Or timeoutSeconds>300 Then WScript.Echo "Threshold/timeout out of range.": WScript.Quit 2
' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。
Set service=GetObject("winmgmts:\\.\root\cimv2")
For elapsed=0 To timeoutSeconds Step 2
    ' 処理解説: WMIの Win32_PerfFormattedData_PerfOS_Processor を照会し、Name,PercentProcessorTime を取得します。
    Set counters=service.ExecQuery("SELECT Name,PercentProcessorTime FROM Win32_PerfFormattedData_PerfOS_Processor WHERE Name='_Total'")
    found=False
' =========================
' コレクション反復ブロック
' =========================
' 詳細設定: 取得したコレクションの各要素を順番に処理し、表示、判定、集計、または出力を行います。
    For Each counter In counters
        cpu=CDbl(counter.PercentProcessorTime)
        found=True
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
        WScript.Echo "CPU=" & cpu & "% elapsed=" & elapsed & "s"
    Next
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 正常終了または検証失敗時の終了コードを設定し、呼び出し元へ処理結果を伝えてスクリプトを停止します。
    If Not found Then WScript.Echo "CPU counter unavailable.": WScript.Quit 1
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 正常終了または検証失敗時の終了コードを設定し、呼び出し元へ処理結果を伝えてスクリプトを停止します。
    If cpu<threshold Then WScript.Echo "Below threshold; safe to continue.": WScript.Quit 0
    ' 処理解説: 次の処理まで指定されたミリ秒だけ待機します。
    If elapsed<timeoutSeconds Then WScript.Sleep 2000
Next
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
WScript.Echo "Timed out while CPU remained above threshold."
' =========================
' 終了処理ブロック
' =========================
' 詳細設定: 正常終了または検証失敗時の終了コードを設定し、呼び出し元へ処理結果を伝えてスクリプトを停止します。
WScript.Quit 1
