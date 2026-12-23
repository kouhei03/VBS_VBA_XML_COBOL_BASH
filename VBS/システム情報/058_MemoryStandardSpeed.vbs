' ファイル概要: メモリ規格と速度。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 058_MemoryStandardSpeed.vbs
' 実行結果: メモリ規格と速度処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。
Dim service
Dim modules
Dim module
Dim memoryTypeName
' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。
Set service = GetObject("winmgmts:\\.\root\cimv2")
' 処理解説: WMIの Win32_PhysicalMemory を照会し、DeviceLocator, SMBIOSMemoryType, MemoryType, Speed, ConfiguredClockSpeed を取得します。
Set modules = service.ExecQuery("SELECT DeviceLocator, SMBIOSMemoryType, MemoryType, Speed, ConfiguredClockSpeed FROM Win32_PhysicalMemory")
' =========================
' コレクション反復ブロック
' =========================
' 詳細設定: 取得したコレクションの各要素を順番に処理し、表示、判定、集計、または出力を行います。
For Each module In modules
    Select Case module.SMBIOSMemoryType
        Case 24: memoryTypeName = "DDR3"
        Case 26: memoryTypeName = "DDR4"
        Case 30: memoryTypeName = "LPDDR4"
        Case 34: memoryTypeName = "DDR5"
        Case 35: memoryTypeName = "LPDDR5"
        Case 21: memoryTypeName = "DDR2"
        Case 20: memoryTypeName = "DDR"
        Case Else: memoryTypeName = "Other/unknown SMBIOS code " & module.SMBIOSMemoryType
    End Select
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
    WScript.Echo module.DeviceLocator & ": " & memoryTypeName
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
    WScript.Echo "Speed=" & module.Speed & " MHz; ConfiguredClockSpeed=" & module.ConfiguredClockSpeed & " MHz"
Next
