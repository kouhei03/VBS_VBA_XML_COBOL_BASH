' ファイル概要: ローカルユーザープロファイルのLoaded状態とNTUSER.DATの存在だけを確認します。ハイブ編集なし。
' 実行方法: cscript //nologo 172_UserHiveInventory.vbs
' 実行結果: プロファイルとNTUSER.DAT存在確認（編集なし）。処理結果や状態はコンソールに表示されます。
' 処理解説: WMIの照会結果を列挙し、条件に一致する情報を処理します。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' 詳細設定: 処理で使用するオブジェクト、引数、状態値、パス、集計値を実行前に宣言し、スコープと役割を明確にします。

Dim fso
Dim service
Dim profiles
Dim profile
Dim hivePath

' =========================
' ファイルシステムオブジェクト初期化ブロック
' =========================
' 詳細設定: CreateObjectでFileSystemObjectを生成し、パス解決、存在確認、読込、書込、コピー、移動、削除を行います。

Set fso = CreateObject("Scripting.FileSystemObject")

' =========================
' ローカルWMI接続ブロック
' =========================
' 詳細設定: \\.\root\cimv2へ接続して、ローカルWindowsのプロセス、サービス、イベント等の管理情報を読み取ります。

Set service = GetObject("winmgmts:\\.\root\cimv2")
' 処理: WMIの照会結果を処理します。
Set profiles = service.ExecQuery("SELECT LocalPath, Loaded, Special FROM Win32_UserProfile")
For Each profile In profiles
    If Not profile.Special And Not IsNull(profile.LocalPath) Then
        hivePath = fso.BuildPath(profile.LocalPath, "NTUSER.DAT")
        WScript.Echo "Profile=" & profile.LocalPath & " Loaded=" & profile.Loaded & _
            " NTUSER.DAT=" & fso.FileExists(hivePath)
    End If
Next
