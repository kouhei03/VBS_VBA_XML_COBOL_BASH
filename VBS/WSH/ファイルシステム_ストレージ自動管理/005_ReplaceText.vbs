' ファイル概要: テキストファイル内の文字列を置換し、元ファイルを.bakとして保存します。
' 実行方法: Usage: cscript //nologo 005_ReplaceText.vbs <file> <old-text> <new-text>
' 実行結果: テキスト置換と元ファイルの`.bak`保存。処理結果や状態はコンソールに表示されます。
' 処理解説: FileSystemObjectで対象パスを確認し、ファイルやフォルダーを処理します。
Option Explicit

' =========================
' 変数宣言ブロック
' =========================
' fso: ファイルおよびフォルダー操作を提供するScripting.FileSystemObject。

' path: コマンド引数で指定された対象ファイルを絶対パスに正規化した値。
' oldText: ファイル内で検索する置換元文字列。
' newText: oldTextと一致した箇所へ書き換える置換後文字列。
' inputFile/output: テキストファイルの読み込みまたは書き込みを行うTextStreamオブジェクト。
' content: 対象ファイルの全内容を一時的に保持する文字列。
' tempPath: 書き込み完了前の作業用ファイルパス。
' backupPath: 処理後に元内容を保存するバックアップファイルのパス。
Dim fso
Dim path
Dim oldText
Dim newText
Dim inputFile
Dim content
Dim tempPath
Dim backupPath
Dim output

' =========================
' コマンドライン引数ブロック
' =========================
' Arguments.Countが厳密に3かを確認し、ファイルパス、置換元、置換先がすべて指定されていることを要求します。

' cscript //nologoの呼び出し例を示し、検証に失敗した場合は終了コード2を返します。
If WScript.Arguments.Count <> 3 Then
    WScript.Echo "Usage: cscript //nologo 005_ReplaceText.vbs <file> <old-text> <new-text>"
    WScript.Quit 2
End If

' =========================
' FileSystemObject初期化ブロック
' =========================
' COMオブジェクトを生成し、相対パスをファイルシステム上の絶対パスへ変換します。

' 置換元が空文字の場合、すべての位置が一致してしまうため処理対象外として終了します。
' 対象パスが通常ファイルとして存在しない場合も同じく終了コード2で拒否します。
Set fso = CreateObject("Scripting.FileSystemObject")
path = fso.GetAbsolutePathName(WScript.Arguments(0))
oldText = WScript.Arguments(1)
newText = WScript.Arguments(2)
If Not fso.FileExists(path) Or oldText = "" Then
    WScript.Echo "File must exist and old-text must not be empty."
    WScript.Quit 2
End If

' =========================
' 出力先の事前検証ブロック
' =========================
' 元ファイルの隣へバックアップ(.bak)と作業用(.replace.tmp)を作成するため、

' 同名ファイルが既に存在する場合は上書きせず終了コード1で中断します。
' これにより、誤った再実行で既存のバックアップや作業途中データを破損しません。
backupPath = path & ".bak"
tempPath = path & ".replace.tmp"
If fso.FileExists(backupPath) Or fso.FileExists(tempPath) Then
    WScript.Echo "Backup or temporary file already exists; refusing to overwrite."
    WScript.Quit 1
End If

' =========================
' 入力ファイル読み込みブロック
' =========================
' OpenTextFileの第2引数1は読み取り専用モード、第3引数Falseはファイル不存在時の新規作成禁止、

' 第4引数-2はシステム既定の文字コードで読み込む設定です。ReadAllで全内容を取得し、処理後に閉じます。
Set inputFile = fso.OpenTextFile(path, 1, False, -2)
content = inputFile.ReadAll
inputFile.Close

' =========================
' 置換対象存在確認ブロック
' =========================
' InStrで置換元文字列が少なくとも1か所含まれるかを確認します。

' 検索結果が0なら置換不要と判断し、元ファイルを変更せず終了コード1を返します。
If InStr(content, oldText) = 0 Then
    WScript.Echo "Text not found; file unchanged."
    WScript.Quit 1
End If

' =========================
' 文字列置換ブロック
' =========================
' Replaceの第3～第6引数は、置換元、置換先、開始位置、置換回数、文字比較モードです。

' ここでは開始位置0で先頭から、置換回数-1ですべての一致箇所を、比較モード0で大文字・小文字を区別して置換します。
content = Replace(content, oldText, newText, 0, -1, 0)

' =========================
' 作業用ファイルへの書き込みブロック
' =========================
' CreateTextFileの第2引数Falseは既存ファイルを上書きしない設定、第3引数TrueはUnicode形式で保存する設定です。

' 元ファイルへ直接上書きする前にtempPathへ書き、書き込み完了後にTextStreamを閉じてリソースを解放します。
Set output = fso.CreateTextFile(tempPath, False, True)
output.Write content
output.Close

' =========================
' バックアップ・更新ブロック
' =========================
' 最初に元ファイルを上書き禁止で.bakへコピーし、元ファイルを削除した後、

' 作業用ファイルを元のパスへ移動して置換処理を完了します。
' この順序ではバックアップが作成された後にのみ元ファイルの変更が行われます。
fso.CopyFile path, backupPath, False
fso.DeleteFile path, True
fso.MoveFile tempPath, path

' =========================
' 結果出力ブロック
' =========================
' 正常完了時に更新済みであることと、元ファイルが保存されたバックアップパスをコンソールへ表示します。

WScript.Echo "Updated; backup: " & backupPath
