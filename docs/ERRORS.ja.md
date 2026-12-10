# PDF Reader PQ 1.0.3 エラーと復旧

[English](ERRORS.en.md) · [API](API.ja.md) · [旧版からの移行](MIGRATION.ja.md)

通常の失敗は呼出し元へ返します。`PDF_ReadText`ではBoolean、`PDF_ReadTextFromPath`ではDictionaryの`Success`を確認してください。Dictionaryの割当て自体ができない場合は`Nothing`を許容します。APIは内部でエラーMsgBoxを表示せず、`End`、`Stop`、`Application.Quit`も使用しません。

## 重要度と結果

| Severity | 意味 | 戻り値と次の対応 |
|---|---|---|
| 0 | 正常。必要な読取り・解析・出力と重要な終了処理が完了した。 | `True`／`Success=True`。 |
| 1 | 警告。結果の正確性と安全性に影響しない表示・外観の失敗や、安全に代替できた互換性問題。 | `True`／`Success=True`。`Warnings`を確認する。 |
| 2 | 今回の処理が失敗した。取消、入力・環境の問題、出力前の競合、安全に復旧できた書込み失敗など。 | `False`／`Success=False`。原因を解消してから再実行できる。 |
| 3 | 安全な終了・復旧を確認できない。 | `False`／`Success=False`。`RecoveryRequired=True`。影響範囲の再実行を制限する。 |

成功時の`ErrorCode`と`ErrorMessage`は空文字です。警告は改行区切りのStringである`Warnings`に入ります。必要な処理の失敗を警告扱いで成功にはしません。

失敗時は`Text`を空文字、`PageCount`を0、`RawRows`をEmpty、`Tables`と`TableInfo`を空のCollectionにします。途中まで取得できたデータを正常な読取り結果として利用しないでください。

`PDF_GetLastError`は`ErrorCode`、`ErrorMessage`と診断9キーを返します。キーと型は[API](API.ja.md)を参照してください。直近の必要な呼出しの後で取得し、記録してください。再入を`BUSY`で拒否した呼出しは、進行中の主呼出しの診断を上書きしません。

## 主エラーと終了処理のエラー

`ErrorCode`、`ErrorStage`、`NativeErrorNumber`、`NativeErrorSource`、`NativeErrorDescription`は、保存できた主エラーを表します。Nativeの項目は元のVBA `Err`情報であり、ライブラリ自身が発生させたエラーを含む場合もあります。

後処理でも失敗した場合は、主エラーを維持したまま`ErrorMessage`へ説明を追加し、必要に応じてSeverityとRecoveryScopeを引き上げます。そのため、コードだけで重要度を決めないでください。たとえば主コードが`SHEET_UPDATE_ERROR`のまま、復旧失敗によりSeverity 3になる場合があります。

未知のエラーを無条件で再試行しません。Power QueryのImplementation 1.3が非対応と確認された場合など、明確に対応する互換性フォールバックは原則1回に限ります。代替後に必要な処理が完了すれば、警告付きで成功します。

## RecoveryScope

| 値 | 意味 |
|---|---|
| 空文字 | この呼出しでは復旧制限を追加していない。 |
| `WORKBOOK` | このモジュールのシート出力を制限する。出力復旧の問題だけなら、`PDF_ReadTextFromPath`によるデータ取得は引き続き利用できる。 |
| `MODULE_SESSION` | 重要なExcel設定の復元失敗、所有する一時ブックを閉じられない場合など。このモジュールの両読取りAPIを制限する。 |

両方の問題がある場合は`MODULE_SESSION`を返します。制限はこのVBAモジュールのメモリ内で保持します。複雑な永続状態管理や自動復旧エンジンはありません。

`RecoveryRequired`は**今回の呼出し**の結果です。出力だけに復旧制限が残っているとき、その後のデータAPIが成功すれば、その結果は`RecoveryRequired=False`になります。これで出力の問題が解決したことにはなりません。次のシートAPIは未解消の出力制限を通知します。

## OutputState

| 値 | 今回のシート更新の状態 |
|---|---|
| `UNTOUCHED` | シート書込みを開始していない。データAPIの通常の値でもある。 |
| `WRITING` | 更新処理の途中。通常は返却時に別の状態になる。返された場合は完成した出力として扱わない。 |
| `ROLLED_BACK` | 変更した管理範囲の旧値と管理情報を戻す処理が完了した。独自の数式・書式・コメントを完全に復元する意味ではない。 |
| `PUBLISHED` | 新しい出力値と管理情報を書き込んだ。重要な終了処理の失敗により、最終結果が失敗になることはある。 |
| `ROLLBACK_FAILED` | 復旧を確認できなかった。残った出力と退避ブックを保全し、確認が必要。 |

**`False`だからシートが未変更とは限りません。** `OutputState`とSeverityを合わせて確認します。たとえば`PUBLISHED`後に一時ブックを閉じられなければ、出力は存在してもSeverity 3です。`UNTOUCHED`も今回の状態なので、過去に発生した復旧問題を解消したという意味ではありません。

## 主なエラーコード

コードは日英で共通です。説明は版の言語で返し、ExcelやPower Query由来の説明は利用環境の言語を含む場合があります。次表は診断のための分類です。

| 分類 | コード | 対応の目安 |
|---|---|---|
| 取消・再入 | `CANCELLED`、`BUSY` | 取消は通常の失敗。進行中の呼出しがある場合は完了を待つ。 |
| 引数・パス | `EMPTY_PATH`、`INVALID_PATH`、`INVALID_EXTENSION`、`FILE_NOT_FOUND`、`INVALID_OPTION`、`INVALID_CALL`、`DIALOG_ERROR` | パス、Boolean引数、呼出し場所を確認する。セル数式からは呼び出さない。 |
| 読取り環境 | `PQ_UNSUPPORTED`、`PQ_CREDENTIAL_REQUIRED`、`PQ_PRIVACY_BLOCKED`、`ACCESS_DENIED` | PQの対応、ファイルの権限、資格情報、プライバシー設定を確認する。 |
| PDF・読取り | `PDF_ENCRYPTED`、`PQ_REFRESH_ERROR`、`NO_TEXT_EXTRACTED`、`NO_PAGE_DATA` | PDFが読取り可能か、必要な文字があるかを確認する。OCRやパスワード解除は行わない。 |
| データ・容量 | `INVALID_PQ_SCHEMA`、`INVALID_PQ_DATA`、`INVALID_RESULT`、`PDF_TOO_LARGE`、`CELL_TEXT_TOO_LONG`、`OUTPUT_LIMIT` | [APIの上限](API.ja.md#対応範囲と上限)とPDFを確認する。長いデータを黙って切り捨てない。 |
| ブック・シート | `INVALID_WORKBOOK`、`WORKBOOK_PROTECTED`、`SHEET_PROTECTED`、`NO_VISIBLE_SHEET`、`SHEET_TYPE_CONFLICT`、`SHEET_CONFLICT` | 出力先、保護、同名シート、表示シートの有無を確認する。タグなし旧シートは[手動移行](MIGRATION.ja.md)する。 |
| 管理範囲・書込み | `OUTPUT_RANGE_CONFLICT`、`OUTPUT_METADATA_ERROR`、`OUTPUT_VERIFY_FAILED`、`SHEET_UPDATE_ERROR` | 拡張先の値・数式、管理情報、出力状態を確認する。管理タグを捏造して回避しない。 |
| 復旧・終了 | `OUTPUT_ROLLBACK_FAILED`、`OUTPUT_RECOVERY_REQUIRED`、`CLEANUP_FAILED`、`RECOVERY_REQUIRED` | Severity、RecoveryScope、OutputStateを確認し、下記の復旧手順へ進む。 |
| その他 | `UNEXPECTED_ERROR` | 元のErr情報と説明を記録し、繰り返し実行する前に原因を調べる。 |

## Severity 3の復旧手順

復旧失敗時の退避は、管理範囲の**値を入れた、別の未保存ブック**です。既存の出力があった場合に作られ、復旧を確認できなければ残します。完全なブックの複製ではなく、独自の数式、書式、コメント等のバックアップにはなりません。常に退避ブックが存在するとは限りません。

1. 問題が起きたブックで、元の良好なファイルを上書き保存しないでください。エラーコード、説明、Severity、RecoveryScope、OutputState、元のErr情報を記録します。
2. **Excelや対象ブックを閉じる前に、残っている退避ブックをExcelの「名前を付けて保存」で別ファイルへ保存します。** エラーメッセージのブック名と内容を確認してください。出力値だけの退避ブックは、たとえば`.xlsx`として保存できます。問題が起きたブックの現状も残す場合は、元ファイルとは別名にします。
3. 保存した退避値と現在の出力を比較し、必要な値を別の通常シートへ救出するか、内容を確認して復元します。独自数式は退避時の計算結果としてしか残りません。数式・書式まで必要なら、移行前などの元ブックのバックアップを使用します。
4. 管理情報を含む出力シートを安全に使えると確認できない場合は、保全したうえで旧シートを別名へ移し、新しい出力を生成する[移行手順](MIGRATION.ja.md)を使います。参照する数式やマクロも確認します。
5. `MODULE_SESSION`の場合は、失敗が示された重要なExcel設定と、残った所有一時ブックも確認します。呼出し前に意図していた設定へ戻し、必要な情報を保全してから、ライブラリの一時ブックだと確認できるものを処理します。すべての設定を一律に既定値へ変えたり、他のブックやExcelプロセスを終了したりしないでください。
6. 値・設定・一時資源を確認した後に、ライブラリを含むブックを開き直してメモリ内の制限を解除し、再実行します。VBAのリセットやブックの開き直しだけでは、復旧したことの確認になりません。Excel全体の再起動が必要なら、先に他の作業ブックも保存します。

安全なデータ取得APIを利用できる場合でも、復旧用の退避ブックを先に保存してください。

## 取消と表示の失敗

PDF選択の取消とEscは`CANCELLED`として扱います。Escは安全な処理境界で受け付けます。Power Query同期実行中の即時中断は保証しません。書込み・復旧・重要な終了処理中は取消によって処理を途中放棄しません。

ステータスバー、任意の外観、任意の表示設定の失敗は、読取り結果の安全性に影響しなければ警告です。`showProgress=False`でも取消処理は有効です。重要なExcel設定の復元や所有一時ブックの閉鎖失敗は、表示警告とは区別してSeverity 3にします。

MIT License · Copyright (c) 2026 Shin
