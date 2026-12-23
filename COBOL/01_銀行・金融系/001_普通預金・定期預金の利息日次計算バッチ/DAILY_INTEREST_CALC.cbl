>>SOURCE FORMAT FREE
*> ファイル概要: 普通預金・定期預金の利息日次計算バッチ
*> 処理概要: 固定長入力レコードを検証し、業務計算と集計を実行する。
*> 入力概要: *_input.datから業務キー、金額、レート、数量、日付、状態を受け取る。
*> 出力概要: *_output.datへ処理明細を、*_report.datへ件数・合計・エラーを出力する。
*> サンプル番号: 001。実装内容は業務フォルダーごとに個別設定する。

*> ブロック詳細: IDENTIFICATION DIVISION
*> 設定目的: プログラム名称と実行単位を識別する
*> 設定内容: PROGRAM-IDを業務サンプル名に設定する
*> 処理影響: コンパイル後の実行モジュール名と識別子を確定する
IDENTIFICATION DIVISION.
PROGRAM-ID. DAILY-INTEREST-CALC.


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
    SELECT ACCOUNT-FILE ASSIGN TO "account_interest_input.dat"
        ORGANIZATION IS LINE SEQUENTIAL
        FILE STATUS IS WS-ACCOUNT-FILE-STATUS.
    SELECT INTEREST-FILE ASSIGN TO "daily_interest_output.dat"
        ORGANIZATION IS LINE SEQUENTIAL
        FILE STATUS IS WS-INTEREST-FILE-STATUS.
    SELECT REPORT-FILE ASSIGN TO "daily_interest_report.dat"
        ORGANIZATION IS LINE SEQUENTIAL
        FILE STATUS IS WS-REPORT-FILE-STATUS.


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

*> ブロック詳細: ACCOUNT-FILE
*> 設定目的: 入力レコードの読み込み形式を定義する
*> 設定内容: 業務キー、金額、レート、数量、日付、状態を宣言する
*> 処理影響: 不正な桁数や型のレコードを検証対象として処理する
FD ACCOUNT-FILE.

*> ブロック詳細: ACCOUNT-RECORD
*> 設定目的: 業務レコードまたは作業領域を定義する
*> 設定内容: 桁数と型を固定し、初期値が必要な項目を設定する
*> 処理影響: 入力検証と計算処理でデータ型を明確に扱えるようにする
01 ACCOUNT-RECORD.
   05 AC-ACCOUNT-TYPE    PIC X(1).
   05 AC-ACCOUNT-NO      PIC X(10).
   05 AC-BALANCE         PIC S9(13)V99.
   05 AC-ANNUAL-RATE     PIC 9(3)V9(4).
   05 AC-MATURITY-DATE   PIC X(8).


*> ブロック詳細: INTEREST-FILE
*> 設定目的: 処理明細の出力レコードを定義する
*> 設定内容: 固定幅の出力文字列をレベル01で宣言する
*> 処理影響: 口座別または業務別の計算結果を一行ずつ保存する
FD INTEREST-FILE.

*> ブロック詳細: INTEREST-RECORD
*> 設定目的: 業務レコードまたは作業領域を定義する
*> 設定内容: 桁数と型を固定し、初期値が必要な項目を設定する
*> 処理影響: 入力検証と計算処理でデータ型を明確に扱えるようにする
01 INTEREST-RECORD         PIC X(95).


*> ブロック詳細: REPORT-FILE
*> 設定目的: レポート出力レコードを定義する
*> 設定内容: 固定幅のレポート文字列をレベル01で宣言する
*> 処理影響: 件数、合計、エラー一覧を読みやすい行形式で記録する
FD REPORT-FILE.

*> ブロック詳細: REPORT-RECORD
*> 設定目的: レポート文字列の作業領域を定義する
*> 設定内容: レポート全行を固定文字列領域に保持する
*> 処理影響: 件数、合計、エラー内容をレポートへ確実に書き込む
01 REPORT-RECORD           PIC X(95).


*> ブロック詳細: WORKING-STORAGE SECTION
*> 設定目的: 処理中に保持する状態、計算値、編集値を定義する
*> 設定内容: ファイル状態、集計値、件数、出力書式を初期値付きで宣言する
*> 処理影響: レコード処理間でデータを保持し、終了時に正しい集計を出力する
WORKING-STORAGE SECTION.

*> ブロック詳細: WS-FILE-FLAGS
*> 設定目的: 業務レコードまたは作業領域を定義する
*> 設定内容: 桁数と型を固定し、初期値が必要な項目を設定する
*> 処理影響: 入力検証と計算処理でデータ型を明確に扱えるようにする
01 WS-FILE-FLAGS.
   05 WS-ACCOUNT-FILE-STATUS PIC XX.
   05 WS-INTEREST-FILE-STATUS PIC XX.
   05 WS-REPORT-FILE-STATUS  PIC XX.
   05 WS-EOF-FLAG            PIC X VALUE "N".
   05 WS-PROCESS-DATE        PIC X(8) VALUE "20260131".


*> ブロック詳細: WS-CALCULATION
*> 設定目的: 業務計算に必要な作業値を保持する
*> 設定内容: 金額、レート、数量、計算結果、合計、件数を宣言する
*> 処理影響: レコードごとの計算と全体集計を分離して正確に処理する
01 WS-CALCULATION.
   05 WS-BALANCE             PIC S9(13)V99.
   05 WS-RATE                PIC 9(3)V9(4).
   05 WS-DAILY-INTEREST      PIC S9(13)V99.
   05 WS-TOTAL-ORDINARY      PIC S9(13)V99 VALUE ZERO.
   05 WS-TOTAL-TIME-DEPOSIT  PIC S9(13)V99 VALUE ZERO.
   05 WS-TOTAL-INTEREST      PIC S9(13)V99 VALUE ZERO.
   05 WS-ORDINARY-COUNT      PIC 9(9) VALUE ZERO.
   05 WS-TIME-DEPOSIT-COUNT  PIC 9(9) VALUE ZERO.
   05 WS-ERROR-COUNT         PIC 9(9) VALUE ZERO.
   05 WS-ACCOUNT-COUNT       PIC 9(9) VALUE ZERO.


*> ブロック詳細: WS-FORMATTED
*> 設定目的: 数値出力の表示形式を定義する
*> 設定内容: 桁区切りを含む編集用PIC項目を設定する
*> 処理影響: レポートや明細を読みやすい数値形式に変換する
01 WS-FORMATTED.
   05 WS-BALANCE-OUT         PIC -(12)9.99.
   05 WS-RATE-OUT            PIC 999.9999.
   05 WS-INTEREST-OUT        PIC -(12)9.99.
   05 WS-TOTAL-OUT           PIC -(12)9.99.
   05 WS-COUNT-OUT           PIC ZZZZZZZ9.


*> ブロック詳細: WS-OUTPUT-LINE
*> 設定目的: 明細出力の項目配置を定義する
*> 設定内容: 区切り、日付、キー、金額、レート、数量、結果を並べる
*> 処理影響: 固定幅の明細レコードを一貫した列で出力する
01 WS-OUTPUT-LINE.
   05 FILLER                 PIC X(2) VALUE SPACES.
   05 OUT-PROCESS-DATE       PIC X(8).
   05 FILLER                 PIC X(2) VALUE SPACES.
   05 OUT-ACCOUNT-TYPE       PIC X(1).
   05 FILLER                 PIC X(2) VALUE SPACES.
   05 OUT-ACCOUNT-NO         PIC X(10).
   05 FILLER                 PIC X(2) VALUE SPACES.
   05 OUT-BALANCE            PIC X(18).
   05 FILLER                 PIC X(2) VALUE SPACES.
   05 OUT-RATE               PIC X(8).
   05 FILLER                 PIC X(2) VALUE SPACES.
   05 OUT-INTEREST           PIC X(18).
   05 FILLER                 PIC X(5) VALUE SPACES.
   05 OUT-MATURITY-DATE      PIC X(8).
   05 FILLER                 PIC X(9) VALUE SPACES.


*> ブロック詳細: WS-REPORT-LINE
*> 設定目的: レポート文字列の作業領域を定義する
*> 設定内容: レポート全行を固定文字列領域に保持する
*> 処理影響: 件数、合計、エラー内容をレポートへ確実に書き込む
01 WS-REPORT-LINE PIC X(95).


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
    OPEN INPUT ACCOUNT-FILE
    IF WS-ACCOUNT-FILE-STATUS NOT = "00"
        DISPLAY "ERROR: Cannot open account_interest_input.dat"
            UPON STDERR
        MOVE 1 TO RETURN-CODE
        STOP RUN
    END-IF

    OPEN OUTPUT INTEREST-FILE REPORT-FILE
    IF WS-INTEREST-FILE-STATUS NOT = "00"
        DISPLAY "ERROR: Cannot open daily_interest_output.dat"
            UPON STDERR
        MOVE 1 TO RETURN-CODE
        CLOSE ACCOUNT-FILE
        STOP RUN
    END-IF
    IF WS-REPORT-FILE-STATUS NOT = "00"
        DISPLAY "ERROR: Cannot open daily_interest_report.dat"
            UPON STDERR
        MOVE 1 TO RETURN-CODE
        CLOSE ACCOUNT-FILE INTEREST-FILE
        STOP RUN
    END-IF

    MOVE "PROCESS-DATE ACCOUNT-NO TYPE    BALANCE"
        TO WS-REPORT-LINE
    WRITE REPORT-RECORD FROM WS-REPORT-LINE
    MOVE SPACES TO WS-REPORT-LINE
    STRING "PROCESS DATE: " WS-PROCESS-DATE
        DELIMITED BY SIZE INTO WS-REPORT-LINE
    WRITE REPORT-RECORD FROM WS-REPORT-LINE

    PERFORM UNTIL WS-EOF-FLAG = "Y"
        READ ACCOUNT-FILE
            AT END
                MOVE "Y" TO WS-EOF-FLAG
            NOT AT END
                PERFORM PROCESS-ACCOUNT
        END-READ
    END-PERFORM

    PERFORM WRITE-SUMMARY
    CLOSE ACCOUNT-FILE INTEREST-FILE REPORT-FILE
    DISPLAY "Daily interest calculation completed."
    STOP RUN.


*> ブロック詳細: PROCESS-ACCOUNT
*> 設定目的: 口座レコードの検証と区分別処理を行う
*> 設定内容: 口座区分、残高、レート、満期日を確認する
*> 処理影響: 区分ごとの計算結果を明細へ出力し、不正口座はエラー集計する
PROCESS-ACCOUNT.
    ADD 1 TO WS-ACCOUNT-COUNT
    IF AC-BALANCE IS NOT NUMERIC
        OR AC-ANNUAL-RATE IS NOT NUMERIC
        PERFORM WRITE-INVALID-ACCOUNT
        ADD 1 TO WS-ERROR-COUNT
    ELSE
        MOVE AC-BALANCE TO WS-BALANCE
        MOVE AC-ANNUAL-RATE TO WS-RATE
        MOVE ZERO TO WS-DAILY-INTEREST

        EVALUATE AC-ACCOUNT-TYPE
            WHEN "1"
                IF WS-BALANCE >= ZERO
                    PERFORM CALCULATE-ORDINARY
                    PERFORM WRITE-DETAIL
                ELSE
                    PERFORM WRITE-INVALID-ACCOUNT
                    ADD 1 TO WS-ERROR-COUNT
                END-IF
            WHEN "2"
                IF WS-BALANCE >= ZERO
                    AND AC-MATURITY-DATE >= WS-PROCESS-DATE
                    PERFORM CALCULATE-TIME-DEPOSIT
                    PERFORM WRITE-DETAIL
                ELSE
                    IF WS-BALANCE < ZERO
                        PERFORM WRITE-INVALID-ACCOUNT
                        ADD 1 TO WS-ERROR-COUNT
                    ELSE
                        CONTINUE
                    END-IF
                END-IF
            WHEN OTHER
                PERFORM WRITE-INVALID-ACCOUNT
                ADD 1 TO WS-ERROR-COUNT
        END-EVALUATE

    END-IF.


*> ブロック詳細: CALCULATE-ORDINARY
*> 設定目的: 通常区分の計算を行う
*> 設定内容: 残高、レート、基準日数を使用して四捨五入計算する
*> 処理影響: 区分別合計と全体合計へ計算結果を加算する
CALCULATE-ORDINARY.
    COMPUTE WS-DAILY-INTEREST ROUNDED =
        WS-BALANCE * WS-RATE / 36500
    ADD WS-DAILY-INTEREST TO WS-TOTAL-ORDINARY
    ADD WS-DAILY-INTEREST TO WS-TOTAL-INTEREST
    ADD 1 TO WS-ORDINARY-COUNT.


*> ブロック詳細: CALCULATE-TIME-DEPOSIT
*> 設定目的: 期間区分の計算を行う
*> 設定内容: 残高、レート、満期条件を使用して計算する
*> 処理影響: 期間区分合計と全体合計へ計算結果を加算する
CALCULATE-TIME-DEPOSIT.
    COMPUTE WS-DAILY-INTEREST ROUNDED =
        WS-BALANCE * WS-RATE / 36500
    ADD WS-DAILY-INTEREST TO WS-TOTAL-TIME-DEPOSIT
    ADD WS-DAILY-INTEREST TO WS-TOTAL-INTEREST
    ADD 1 TO WS-TIME-DEPOSIT-COUNT.


*> ブロック詳細: WRITE-DETAIL
*> 設定目的: 処理結果の明細行を生成する
*> 設定内容: 日付、キー、状態、金額、レート、数量、結果を編集する
*> 処理影響: 明細ファイルへ一行ずつ出力する
WRITE-DETAIL.
    MOVE WS-PROCESS-DATE TO OUT-PROCESS-DATE
    MOVE AC-ACCOUNT-TYPE TO OUT-ACCOUNT-TYPE
    MOVE AC-ACCOUNT-NO TO OUT-ACCOUNT-NO
    MOVE WS-BALANCE TO WS-BALANCE-OUT
    MOVE WS-BALANCE-OUT TO OUT-BALANCE
    MOVE WS-RATE TO WS-RATE-OUT
    MOVE WS-RATE-OUT TO OUT-RATE
    MOVE WS-DAILY-INTEREST TO WS-INTEREST-OUT
    MOVE WS-INTEREST-OUT TO OUT-INTEREST
    MOVE AC-MATURITY-DATE TO OUT-MATURITY-DATE
    MOVE SPACES TO INTEREST-RECORD
    MOVE WS-OUTPUT-LINE TO INTEREST-RECORD
    WRITE INTEREST-RECORD.


*> ブロック詳細: WRITE-INVALID-ACCOUNT
*> 設定目的: 不正口座の監査情報を記録する
*> 設定内容: 口座番号とエラー理由をレポート領域へ設定する
*> 処理影響: 口座ごとの異常をレポートへ残し、処理を継続する
WRITE-INVALID-ACCOUNT.
    MOVE SPACES TO WS-REPORT-LINE
    STRING "INVALID ACCOUNT: " AC-ACCOUNT-NO
        DELIMITED BY SIZE INTO WS-REPORT-LINE
    WRITE REPORT-RECORD FROM WS-REPORT-LINE.


*> ブロック詳細: WRITE-SUMMARY
*> 設定目的: 処理件数と合計をレポートへ出力する
*> 設定内容: 処理件数、合計金額、エラー件数を編集する
*> 処理影響: バッチ終了時の確認情報をレポートへ記録する
WRITE-SUMMARY.
    MOVE SPACES TO WS-REPORT-LINE
    STRING "ORDINARY COUNT: " WS-ORDINARY-COUNT
        DELIMITED BY SIZE INTO WS-REPORT-LINE
    WRITE REPORT-RECORD FROM WS-REPORT-LINE

    MOVE WS-TOTAL-ORDINARY TO WS-TOTAL-OUT
    MOVE SPACES TO WS-REPORT-LINE
    STRING "ORDINARY INTEREST: " WS-TOTAL-OUT
        DELIMITED BY SIZE INTO WS-REPORT-LINE
    WRITE REPORT-RECORD FROM WS-REPORT-LINE

    MOVE SPACES TO WS-REPORT-LINE
    STRING "TIME-DEPOSIT COUNT: " WS-TIME-DEPOSIT-COUNT
        DELIMITED BY SIZE INTO WS-REPORT-LINE
    WRITE REPORT-RECORD FROM WS-REPORT-LINE

    MOVE WS-TOTAL-TIME-DEPOSIT TO WS-TOTAL-OUT
    MOVE SPACES TO WS-REPORT-LINE
    STRING "TIME-DEPOSIT INTEREST: " WS-TOTAL-OUT
        DELIMITED BY SIZE INTO WS-REPORT-LINE
    WRITE REPORT-RECORD FROM WS-REPORT-LINE

    MOVE WS-TOTAL-INTEREST TO WS-TOTAL-OUT
    MOVE SPACES TO WS-REPORT-LINE
    STRING "TOTAL INTEREST: " WS-TOTAL-OUT
        DELIMITED BY SIZE INTO WS-REPORT-LINE
    WRITE REPORT-RECORD FROM WS-REPORT-LINE

    MOVE SPACES TO WS-REPORT-LINE
    STRING "ERROR/INVALID COUNT: " WS-ERROR-COUNT
        DELIMITED BY SIZE INTO WS-REPORT-LINE
    WRITE REPORT-RECORD FROM WS-REPORT-LINE.
