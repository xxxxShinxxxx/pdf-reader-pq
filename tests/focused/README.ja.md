# 重要仕様の native 診断用コピー

製品ソースは変更しない。`instrument.py` が厳密に一致する対象手続き内の行だけを置換し、診断用の宣言と helper を加える。生成物は開発専用であり、配布 BAS に混ぜない。元ソースと診断コピーの SHA-256 は `generated/manifest.json` に記録する。

## 生成と実行

公開準備リポジトリのルートで実行する。生成物は `tests/focused/generated/` に作成される。

```sh
python tests/focused/instrument.py --source source/modPdfReaderPQ.bas
```

実機 runner は、新規の使い捨てブックへ `generated/import_cp932/modPdfReaderPQ.bas` を取り込み、VBE でコンパイルした後、`PQ_TestRun(pdfPath)` を呼ぶ。`pdfPath` には実在し、通常版で読取りに成功する小さい PDF の絶対パスを渡す。戻り値は `Collection`、各要素は `name`、`pass`、`detail` の Dictionary。通常完走時は下記 15 件になる。途中の予期しないエラーは、そのケース名に `_unexpected` を付けた失敗レコードとなる。API・出力ケースでの予期しないエラーは以後のケースを中止する。独立した4件の parser ケースでは、失敗した結果の配列を参照せず、残りの parser ケースを続ける。

この helper は製品の出力シートが既にあるブック、実行中または復旧制限中のモジュールで実行を拒否する。出力先は診断モジュールを取り込んだ `ThisWorkbook`。生成した出力シートは検証用に残すため、同じブックで再実行せず新規ブックを使う。

## 仕様との対応

| 指示領域 | レコード | 具体的な確認 |
|---|---|---|
| ① 任意表示失敗 | `status_warning` | 工程表示の setter で故障。必要な処理は成功し Severity 1、警告に原因を保持する。 |
| ② 表示を管理しない API | `status_suppressed` | `showProgress=False` で StatusBar / DisplayStatusBar の取得、設定・復元、工程 setter の到達回数がすべて 0。 |
| ③ 安全に復旧できた書込み失敗 | `output_rollback` | 2枚目の Changed フラグより前で失敗。Severity 2 / ROLLED_BACK、1枚目の管理領域の値・タグが復旧、未変更2枚目の数式は保持、主 native エラーを保持。 |
| ④ 復旧失敗の範囲 | `output_recovery_scope` | 同じ書込み故障に対して、変更した1枚目の復旧を失敗させる。Severity 3 / WORKBOOK、退避ブックと退避値を保持。sheet API は拒否し、data API は成功する。 |
| ⑤ 読取資源の終了失敗 | `temp_close_global_scope` | **実 PDF を Power Query で読み取る。** 所有する読取一時ブックの close を1回だけ失敗させる。Severity 3 / MODULE_SESSION、両 API を拒否、payload 空、他の設定を復元し、close を再試行しない。 |
| ⑥ 重要設定の独立復元 | `critical_restore_independent` | EnableEvents の復元だけを失敗させる。Severity 3 / MODULE_SESSION とし、DisplayAlerts / ScreenUpdating / EnableCancelKey の復元は継続する。 |
| ⑦ 安全境界の取消 | `cancel_then_retry` | 既存の取消受付境界で native error 18。CANCELLED / Severity 2、payload 空、設定復元、次回の正常処理が可能。実キー押下や同期 PQ 中の即時中断はこのケースでは検証しない。 |
| ⑧ 更新範囲の和集合 | `output_union_corner` | 旧 A1:J11 → 新 A1:H15。双方の管理領域外の J13 の値を保持し、旧範囲だけの I1:J11 を消去する。 |
| 数式インジェクション対策 | `output_formula_literals` | `=1+1`、`+001`、`-0002`、`@sample`、`'literal` をセル先頭に出力。本文と layout の両方で文字列型と Value2 の完全一致、HasFormula=False を確認する。 |
| 1.3 の既知互換性 | `query_implementation_fallback` | 最初の Refresh だけに明確な Implementation 非対応エラーを注入。2回目は実 PDF を Power Query で読み取り、Severity 1 / Success=True / 試行2回を確認する。 |
| Power Query 非対応 | `query_unsupported_once` | Refresh の代わりに Pdf.Tables 未認識エラーを返す。PQ_UNSUPPORTED / Severity 2 / 試行1回、空 payload、必要な終了処理を確認する。 |
| ⑨ 解析 | `parser_page_ids` | 同じ数値を含む異なる Id と長い Id を区別。同一 Id は同じページ番号を保つ。 |
| ⑨ 解析 | `parser_table_trailing_empty` | 表末尾の空列と、既存 TableInfo の Id / Name / RowCount / ColumnCount を保持する。 |
| ⑨ 配列検証 | `parser_non_2d` | 3次元配列を INVALID_PQ_SCHEMA で拒否し、不完全な payload を返さない。 |
| ⑨ 小さい上限 | `parser_small_limits` | 2行×7転送列の小さい配列で、行・データ列・セル数の各引数上限をそれぞれ超過させる。PDF_TOO_LARGE と空 payload を確認する。 |

⑤と2件の query ケースは実際の一時ブック・Query 作成・終了処理を通す。1.3 フォールバックの2回目と⑤は実 PDF を読み取る。他の API ケースは、診断限定の `ReadPdfCore` hook で小さい RawRows を返し、実行管理・出力・復旧の対象経路を確認する。先頭の数式候補はこの診断で明示的に検証し、実 PDF の読取り品質、指定2 PDF の連続読取り、日英一致等の受入試験は無改変の製品 BAS で別に行う。

## 診断終了と証拠

- `PQTestResetOwned` だけが診断中の制限状態を解除する。診断側が保持する読取一時ブックと出力退避ブックだけを閉じる。製品へ回復 API を追加しない。
- 重大故障ケースでは、状態・退避資源・API の制限を検証してから明示 reset を呼ぶ。正常の製品終了処理では保持された資源を自動再試行しない。
- 開始時の Events / Alerts / ScreenUpdating / CancelKey / StatusBar / DisplayStatusBar は最後に戻す。診断自身の cleanup エラーも失敗レコードとして返す。
- helper のメッセージとコメントは ASCII。モジュール宣言は最初の手続きより前へ挿入する。診断コピーは元のモジュール名を維持するため、製品版と同じブックへ重ねてインポートしない。
- 静的生成成功は実機コンパイルや試験成功を意味しない。runner は manifest、インポート対象のハッシュ、VBE コンパイル結果、15件の結果、Excel bitness/build を一緒に保管する。
- 失敗レコードの detail は ErrorCode / ErrorMessage / ErrorStage と native error の番号・発生元・説明を含む。解析ケースは Success と配列形状・件数を確認してから内容を参照する。Page fixture の型情報も記録する。

## 診断 helper の限定修正

2026-12-02 の診断実行 r06 では先頭11件が PASS、parser 4件は前の `PQ_UNSUPPORTED` が残ったため失敗した。原因は helper の `ClearLastError:` が Sub 呼出しではなく VBA のラベルとして解釈されたこと。`Call ClearLastError` の単独行へ修正した。製品 `PQRun` の呼出しは元から単独行であり、製品ソースの変更は行っていない。

focused helper の同種の「引数なしの裸の手続き名に直結する colon」を監査し、他の該当箇所はなかった。診断 reset 末尾の呼出しも明示的な単独行へ統一した。15件の構成と先に追加した診断・継続処理は維持した。

## native 再実行結果

2026-12-02、root の実機 runner で下記の診断 CP932 BAS を再実行し、**実 VBE コンパイル、15ケース、runner の構造確認3件がすべて PASS**。自然終了し、実行エラー・後処理エラーはなかった。

- 診断 CP932 BAS SHA-256: `7ccf648df090fab866883f6e4929339b6e2ebb732f004dc754fe3bffd1ed488e`
- 元製品ソース SHA-256: `cd1b295f9d16990217cebb213fb029cda6af1469e95c86b94900a4a1e7e6ff29`（変更なし）
- parser の確認結果: ページ番号 `1,2,3,1`、末尾空列を含む表 `2×3`、3次元配列は `INVALID_PQ_SCHEMA`、小さい行・列・セル数上限はすべて `PDF_TOO_LARGE`。

これは故障点と fixture を加えた診断コピーの結果であり、実 PDF の読取り品質や連続読取りを確認する無改変製品 BAS の受入結果とは分けて扱う。無改変版の日英 API・実 PDF の結果は別 runner の Evidence を参照する。`STATIC_CHECK.json` は診断生成時点の静的確認記録であり、native の確定結果はこのハッシュに対応する実機 runner の記録に基づく。
