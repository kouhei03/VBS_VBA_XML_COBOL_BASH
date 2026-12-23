' ファイル概要: ライセンス情報をレジストリへ保存・暗号化する処理はしません。
' 実行方法: cscript //nologo 182_LicenseStorageNotice.vbs
' 実行結果: ライセンス情報を保存しない安全案内。処理結果や状態はコンソールに表示されます。
' 処理解説: Windowsの状態または固定データを確認し、結果を表示します。
Option Explicit

' 取得した値または処理状態をコンソールへ表示します。
' 処理: ライセンス情報を保存しない安全案内。
WScript.Echo "No license value was requested, stored, or transmitted."
' =========================
' コンソール出力ブロック
' =========================
' 詳細設定: 処理結果、警告、取得値、エラー内容をコンソールへ整形して出力し、表示形式と改行を統一します。
WScript.Echo "Use an approved secret manager or the application's documented DPAPI-backed storage."
