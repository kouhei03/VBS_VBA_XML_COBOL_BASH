>>SOURCE FORMAT FREE
*> ファイル概要: 固定長EBCDIC電文のJSON／UTF-8相互変換ゲートウェイ
*> 処理概要: 固定長入力レコードを検証し、業務計算と集計を実行する。
*> 入力概要: *_input.datから業務キー、金額、レート、数量、日付、状態を受け取る。
*> 出力概要: *_output.datへ処理明細を、*_report.datへ件数・合計・エラーを出力する。
*> サンプル番号: 264。実装内容は業務フォルダーごとに個別設定する。

*> ブロック詳細: IDENTIFICATION DIVISION
*> 設定目的: プログラム名称と実行単位を識別する
*> 設定内容: PROGRAM-IDを業務サンプル名に設定する
*> 処理影響: コンパイル後の実行モジュール名と識別子を確定する
IDENTIFICATION DIVISION.
PROGRAM-ID. SAMPLE_264.


*> ブロック詳細: ENVIRONMENT DIVISION
*> 設定目的: 入出力ファイルと実行環境の接続を定義する
*> 設定内容: SELECT句でファイル名、行順編成、FILE STATUSを設定する
*> 処理影響: ファイルオープン時の成功・異常を判定できるようにする
ENVIRONMENT DIVISION.

*> ブロック詳細: INPUT-OUTPUT SECTION
*> 設定目的: 外部ファイルとの論理接続を管理する
*> 設定内容: 各ファイルを固定名称の外部ファイルに割り当てる
*> 処理影響: 入出力先の変更を環境依存設定から分離する
INPUT-OUTPUT SECTION.

*> ブロック詳細: FILE-CONTROL
*> 設定目的: 入力、明細出力、レポート出力のファイル制御を定義する
*> 設定内容: LINE SEQUENTIALとファイルステータス変数を指定する
*> 処理影響: ファイル接続失敗時に異常終了または安全なクローズを行う
FILE-CONTROL.
    SELECT INPUT-FILE ASSIGN TO "sample_264_input.dat"
        ORGANIZATION IS LINE SEQUENTIAL
        FILE STATUS IS WS-INPUT-STATUS.
    SELECT OUTPUT-FILE ASSIGN TO "sample_264_output.dat"
        ORGANIZATION IS LINE SEQUENTIAL
        FILE STATUS IS WS-OUTPUT-STATUS.
    SELECT REPORT-FILE ASSIGN TO "sample_264_report.dat"
        ORGANIZATION IS LINE SEQUENTIAL
        FILE STATUS IS WS-REPORT-STATUS.


*> ブロック詳細: DATA DIVISION
*> 設定目的: レコードレイアウトと作業領域を定義する
*> 設定内容: 入力項目、出力項目、集計項目、編集項目を桁数付きで宣言する
*> 処理影響: 桁あふれとレコード位置ずれを防ぎ、集計結果を保持する
DATA DIVISION.

*> ブロック詳細: FILE SECTION
*> 設定目的: 外部ファイルのレコード構造を宣言する
*> 設定内容: FDとレベル01で固定長または可変出力レコードを定義する
*> 処理影響: READ/WRITE時の項目位置と文字長を一致させる
FILE SECTION.

*> ブロック詳細: INPUT-FILE
*> 設定目的: 入力レコードの読み込み形式を定義する
*> 設定内容: 業務キー、金額、レート、数量、日付、状態を宣言する
*> 処理影響: 不正な桁数や型のレコードを検証対象として処理する
FD INPUT-FILE.

*> ブロック詳細: INPUT-RECORD
*> 設定目的: 業務レコードまたは作業領域を定義する
*> 設定内容: 桁数と型を固定し、初期値が必要な項目を設定する
*> 処理影響: 入力検証と計算処理でデータ型を明確に扱えるようにする
01 INPUT-RECORD.
   05 IN-KEY        PIC X(20).
   05 IN-AMOUNT     PIC 9(13)V99.
   05 IN-RATE       PIC 9(3)V9(4).
   05 IN-QUANTITY   PIC 9(7).
   05 IN-DATE       PIC X(8).
   05 IN-STATUS     PIC X(1).


*> ブロック詳細: OUTPUT-FILE
*> 設定目的: 処理明細の出力レコードを定義する
*> 設定内容: 固定幅の出力文字列をレベル01で宣言する
*> 処理影響: 口座別または業務別の計算結果を一行ずつ保存する
FD OUTPUT-FILE.

*> ブロック詳細: OUTPUT-RECORD
*> 設定目的: 明細出力の項目配置を定義する
*> 設定内容: 区切り、日付、キー、金額、レート、数量、結果を並べる
*> 処理影響: 固定幅の明細レコードを一貫した列で出力する
01 OUTPUT-RECORD     PIC X(120).


*> ブロック詳細: REPORT-FILE
*> 設定目的: レポート出力レコードを定義する
*> 設定内容: 固定幅のレポート文字列をレベル01で宣言する
*> 処理影響: 件数、合計、エラー一覧を読みやすい行形式で記録する
FD REPORT-FILE.

*> ブロック詳細: REPORT-RECORD
*> 設定目的: レポート文字列の作業領域を定義する
*> 設定内容: レポート全行を固定文字列領域に保持する
*> 処理影響: 件数、合計、エラー内容をレポートへ確実に書き込む
01 REPORT-RECORD     PIC X(120).


*> ブロック詳細: WORKING-STORAGE SECTION
*> 設定目的: 処理中に保持する状態、計算値、編集値を定義する
*> 設定内容: ファイル状態、集計値、件数、出力書式を初期値付きで宣言する
*> 処理影響: レコード処理間でデータを保持し、終了時に正しい集計を出力する
WORKING-STORAGE SECTION.

*> ブロック詳細: WS-FILE-STATUS
*> 設定目的: ファイル・処理状態を保持する
*> 設定内容: 各ファイルステータスとEOFフラグを宣言する
*> 処理影響: オープン・読み込み・終了判定を明確に制御する
01 WS-FILE-STATUS.
   05 WS-INPUT-STATUS  PIC XX.
   05 WS-OUTPUT-STATUS PIC XX.
   05 WS-REPORT-STATUS PIC XX.
   05 WS-EOF           PIC X VALUE "N".


*> ブロック詳細: WS-WORK
*> 設定目的: 業務計算に必要な作業値を保持する
*> 設定内容: 金額、レート、数量、計算結果、合計、件数を宣言する
*> 処理影響: レコードごとの計算と全体集計を分離して正確に処理する
01 WS-WORK.
   05 WS-KEY           PIC X(20).
   05 WS-AMOUNT        PIC 9(13)V99 VALUE ZERO.
   05 WS-RATE          PIC 9(3)V9(4) VALUE ZERO.
   05 WS-QUANTITY      PIC 9(7) VALUE ZERO.
   05 WS-DATE          PIC X(8).
   05 WS-STATUS        PIC X(1).
   05 WS-RESULT        PIC 9(13)V99 VALUE ZERO.
   05 WS-TOTAL         PIC 9(13)V99 VALUE ZERO.
   05 WS-COUNT         PIC 9(9) VALUE ZERO.
   05 WS-ERROR-COUNT   PIC 9(9) VALUE ZERO.


*> ブロック詳細: WS-EDIT
*> 設定目的: 数値出力の表示形式を定義する
*> 設定内容: 桁区切りを含む編集用PIC項目を設定する
*> 処理影響: レポートや明細を読みやすい数値形式に変換する
01 WS-EDIT.
   05 WS-AMOUNT-OUT    PIC ZZZZZZZZZZZ9.99.
   05 WS-RATE-OUT      PIC Z99.9999.
   05 WS-RESULT-OUT    PIC ZZZZZZZZZZZ9.99.
   05 WS-TOTAL-OUT     PIC ZZZZZZZZZZZ9.99.


*> ブロック詳細: WS-OUTPUT-LINE
*> 設定目的: 明細出力の項目配置を定義する
*> 設定内容: 区切り、日付、キー、金額、レート、数量、結果を並べる
*> 処理影響: 固定幅の明細レコードを一貫した列で出力する
01 WS-OUTPUT-LINE.
   05 OUT-DATE         PIC X(8).
   05 FILLER           PIC X(1) VALUE SPACE.
   05 OUT-KEY          PIC X(20).
   05 FILLER           PIC X(1) VALUE SPACE.
   05 OUT-STATUS       PIC X(1).
   05 FILLER           PIC X(1) VALUE SPACE.
   05 OUT-AMOUNT       PIC X(16).
   05 FILLER           PIC X(1) VALUE SPACE.
   05 OUT-RATE         PIC X(8).
   05 FILLER           PIC X(1) VALUE SPACE.
   05 OUT-QUANTITY     PIC ZZZZZZ9.
   05 FILLER           PIC X(1) VALUE SPACE.
   05 OUT-RESULT       PIC X(16).
   05 FILLER           PIC X(22) VALUE SPACES.


*> ブロック詳細: WS-REPORT-LINE
*> 設定目的: レポート文字列の作業領域を定義する
*> 設定内容: レポート全行を固定文字列領域に保持する
*> 処理影響: 件数、合計、エラー内容をレポートへ確実に書き込む
01 WS-REPORT-LINE PIC X(120).


*> ブロック詳細: PROCEDURE DIVISION
*> 設定目的: 業務処理の制御フローを実装する
*> 設定内容: ファイルオープン、読み込み、計算、書込み、集計、クローズを定義する
*> 処理影響: 異常系を検証しつつ正常レコードのみ計算結果へ反映する
PROCEDURE DIVISION.

*> ブロック詳細: MAIN-PROCEDURE
*> 設定目的: メイン処理の開始と終了を制御する
*> 設定内容: 入力・出力ファイルを開き、レコードを順次処理する
*> 処理影響: 正常時は集計とクローズを実行し、異常時はエラー終了する
MAIN-PROCEDURE.
    OPEN INPUT INPUT-FILE
    IF WS-INPUT-STATUS NOT = "00"
        DISPLAY "ERROR: Cannot open sample_264_input.dat" UPON STDERR
        MOVE 1 TO RETURN-CODE
        STOP RUN
    END-IF

    OPEN OUTPUT OUTPUT-FILE REPORT-FILE
    IF WS-OUTPUT-STATUS NOT = "00"
        OR WS-REPORT-STATUS NOT = "00"
        DISPLAY "ERROR: Cannot open output files" UPON STDERR
        MOVE 1 TO RETURN-CODE
        CLOSE INPUT-FILE
        STOP RUN
    END-IF

    MOVE SPACES TO WS-REPORT-LINE
    STRING "SAMPLE 264: 固定長EBCDIC電文のJSON／UTF-8相互変換ゲートウェイ" DELIMITED BY SIZE
        INTO WS-REPORT-LINE
    WRITE REPORT-RECORD FROM WS-REPORT-LINE

    PERFORM UNTIL WS-EOF = "Y"
        READ INPUT-FILE
            AT END
                MOVE "Y" TO WS-EOF
            NOT AT END
                PERFORM PROCESS-RECORD
        END-READ
    END-PERFORM

    PERFORM WRITE-SUMMARY
    CLOSE INPUT-FILE OUTPUT-FILE REPORT-FILE
    DISPLAY "Sample 264 completed."
    STOP RUN.


*> ブロック詳細: PROCESS-RECORD
*> 設定目的: 入力レコードの検証と業務処理を行う
*> 設定内容: 数値項目と状態項目を確認して計算対象を判定する
*> 処理影響: 不正レコードはレポートへ記録し、正常レコードのみ集計へ反映する
PROCESS-RECORD.
    IF IN-KEY = SPACES
        OR IN-DATE = SPACES
        OR IN-AMOUNT IS NOT NUMERIC
        OR IN-RATE IS NOT NUMERIC
        OR IN-QUANTITY IS NOT NUMERIC
        PERFORM WRITE-INVALID
    ELSE
        MOVE IN-KEY TO WS-KEY
        MOVE IN-AMOUNT TO WS-AMOUNT
        MOVE IN-RATE TO WS-RATE
        MOVE IN-QUANTITY TO WS-QUANTITY
        MOVE IN-DATE TO WS-DATE
        MOVE IN-STATUS TO WS-STATUS

        IF WS-STATUS = "N"
            PERFORM WRITE-INVALID
        ELSE
            COMPUTE WS-RESULT ROUNDED =
                WS-AMOUNT * WS-QUANTITY / 100
            ADD WS-RESULT TO WS-TOTAL
            ADD 1 TO WS-COUNT
            PERFORM WRITE-DETAIL
        END-IF

    END-IF.


*> ブロック詳細: WRITE-DETAIL
*> 設定目的: 処理結果の明細行を生成する
*> 設定内容: 日付、キー、状態、金額、レート、数量、結果を編集する
*> 処理影響: 明細ファイルへ一行ずつ出力する
WRITE-DETAIL.
    MOVE WS-DATE TO OUT-DATE
    MOVE WS-KEY TO OUT-KEY
    MOVE WS-STATUS TO OUT-STATUS
    MOVE WS-AMOUNT TO WS-AMOUNT-OUT
    MOVE WS-AMOUNT-OUT TO OUT-AMOUNT
    MOVE WS-RATE TO WS-RATE-OUT
    MOVE WS-RATE-OUT TO OUT-RATE
    MOVE WS-QUANTITY TO OUT-QUANTITY
    MOVE WS-RESULT TO WS-RESULT-OUT
    MOVE WS-RESULT-OUT TO OUT-RESULT
    MOVE WS-OUTPUT-LINE TO OUTPUT-RECORD
    WRITE OUTPUT-RECORD.


*> ブロック詳細: WRITE-INVALID
*> 設定目的: 不正レコードの監査情報を記録する
*> 設定内容: エラー件数と不正キーをレポート領域へ設定する
*> 処理影響: 不正レコードを処理対象外とし、集計エラー件数へ反映する
WRITE-INVALID.
    ADD 1 TO WS-ERROR-COUNT
    MOVE SPACES TO WS-REPORT-LINE
    STRING "INVALID: " IN-KEY DELIMITED BY SIZE
        INTO WS-REPORT-LINE
    WRITE REPORT-RECORD FROM WS-REPORT-LINE.


*> ブロック詳細: WRITE-SUMMARY
*> 設定目的: 処理件数と合計をレポートへ出力する
*> 設定内容: 処理件数、合計金額、エラー件数を編集する
*> 処理影響: バッチ終了時の確認情報をレポートへ記録する
WRITE-SUMMARY.
    MOVE SPACES TO WS-REPORT-LINE
    STRING "PROCESS COUNT: " WS-COUNT DELIMITED BY SIZE
        INTO WS-REPORT-LINE
    WRITE REPORT-RECORD FROM WS-REPORT-LINE

    MOVE WS-TOTAL TO WS-TOTAL-OUT
    MOVE SPACES TO WS-REPORT-LINE
    STRING "PROCESS TOTAL: " WS-TOTAL-OUT DELIMITED BY SIZE
        INTO WS-REPORT-LINE
    WRITE REPORT-RECORD FROM WS-REPORT-LINE

    MOVE SPACES TO WS-REPORT-LINE
    STRING "ERROR COUNT: " WS-ERROR-COUNT DELIMITED BY SIZE
        INTO WS-REPORT-LINE
    WRITE REPORT-RECORD FROM WS-REPORT-LINE.
