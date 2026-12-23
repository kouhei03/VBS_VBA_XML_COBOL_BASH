' ファイル概要: 90日以上未使用の非特殊・未ロードプロファイルを確認する（削除なし）。
' 実行方法: Windowsのコマンドプロンプトで、このファイルのフォルダーから以下を実行。
'   cscript //nologo 185_UserProfileRemovalPreflight.vbs
' 実行結果: 90日以上未使用の非特殊・未ロードプロファイルを確認する（削除なし）処理の結果やエラーをコンソールに表示します。

Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。
Dim service
Dim profiles
Dim profile
Dim cutoff
Dim lastUse
Dim oldCount
' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。
Set service = GetObject("winmgmts:\\.\root\cimv2")
' 処理解説: WMIの Win32_UserProfile を照会し、SID, LocalPath, Loaded, Special, LastUseTime を取得します。
Set profiles = service.ExecQuery( _
    "SELECT SID, LocalPath, Loaded, Special, LastUseTime FROM Win32_UserProfile")
cutoff = DateAdd("d", -90, Now)
oldCount = 0
' =========================
' コレクション反復ブロック
' =========================
' 詳細設定: 取得したコレクションの各要素を順番に処理し、表示、判定、集計、または出力を行います。
For Each profile In profiles
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
    If Not profile.Special Then
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
        If Not profile.Loaded Then
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
            If Not IsNull(profile.LastUseTime) Then
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
                If Len(CStr(profile.LastUseTime)) > 0 Then
                    Set lastUse = CreateObject("WbemScripting.SWbemDateTime")
                    lastUse.Value = profile.LastUseTime
' =========================
' 条件分岐ブロック
' =========================
' 詳細設定: 実行条件、存在状態、取得値、エラー値を判定し、該当時と非該当時の処理を分けます。
                    If lastUse.GetVarDate(True) < cutoff Then
                        oldCount = oldCount + 1
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
                        WScript.Echo "Review candidate: " & profile.LocalPath & _
                            "; SID=" & profile.SID & "; last used=" & lastUse.GetVarDate(True)
                    End If
                End If
            End If
        End If
    End If
Next
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
WScript.Echo "Profiles older than 90 days: " & oldCount
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
WScript.Echo "Preflight only; no profile or user data was deleted."
