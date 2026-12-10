# PDF Reader 共通契約

対象は、同じ言語の PQ 版とJS 版を単一の標準モジュールとして交換する業務マクロ。基準は公開済み PDF Reader PQ 1.00。JS 1.0.4との交換試験を実施済み。PQ の引数例とエラー別の対処は日本語・英語の API リファレンスを参照する。[日本語 API](API.ja.md) · [English API](API.md)

PQ の配布ファイルは `modPdfReaderPQ_ja.bas` と `modPdfReaderPQ_en.bas`。後続 JS の予定名は `modPdfReaderJS_ja.bas` と `modPdfReaderJS_en.bas`。日本語は CP932、英語は ASCII、インポート用の改行は CRLF。利用者は必要な1本を選ぶ。各 BAS は共通コードとその製品のエンジンを内蔵する。

## 呼出しと成功条件

```vb
Public Function PDF_ReadText( _
    Optional ByVal pdfPath As Variant, _
    Optional ByVal showText As Variant, _
    Optional ByVal showLayout As Variant) As Boolean
Public Function PDF_ReadTextFromPath( _
    ByVal pdfPath As String, _
    Optional ByVal showProgress As Boolean = True) As Object
Public Function PDF_GetLastError() As Object
```

- `PDF_ReadText` はパスを省略したときだけ PDF を1件選ぶ。明示した空文字は入力エラー。パスは文字列または文字列を持つ単一セル、表示指定は Boolean または Boolean を持つ単一セルの `Value2` を受ける。複数セル、配列、数値や文字列による真偽指定は拒否する。表示指定はそれぞれ省略時 True。非表示側も更新し、両方を隠す場合は別の表示シートを要する。出力先は BAS を取り込んだ `ThisWorkbook`。
- ファイル名の前後の空白を除き、ドライブ絶対パスまたはサーバー名と共有名のある通常の UNC、拡張子 .pdf（大小文字不問）、存在を順に確認する。相対パス、URL、デバイスパス、改行を含むパスは拒否する。呼出し元は VBA マクロ。ワークシート数式からの読取りは拒否する。
- `PDF_ReadTextFromPath` は必須の String を受け、選択ダイアログを開かない。抽出結果を返し、利用者のブックのシート・値・クエリ・接続を変更しない。`showProgress=False` は `StatusBar` と `DisplayStatusBar` の取得・設定・復元をすべて省く。Esc は表示設定から独立し、安全な区切りで受ける。
- 完了かつ Severity が 0 または 1 ならシート API は True、データ API は Success=True。取消・失敗は False。Dictionary を生成できない場合、Object を返す関数は Nothing になり得る。`PDF_GetLastError` は直近に受理した呼出しの診断を新しい Dictionary で返す。初期状態は正常・UNTOUCHED。再入を BUSY で拒否しても進行中の主呼出しの診断は維持する。
- 進捗は工程が変わったときに表示する。Excel 設定は必要な区間で取得し、型を保って復元する。PQ の同期読取り中の即時取消は保証外。JS の Edge 待機や計算設定の切替時期は JS 側で管理する。失敗は戻り値と診断で通知し、API から MsgBox・End・Stop・Application.Quit を実行しない。

## データと診断

遅延バインディングの `Scripting.Dictionary` をキー名で読む。末尾のエンジン固有キーを許容し、キーの総数・列挙順を契約に含めない。次表で「診断」と示した11キーを getter にも返す。

| キー | VBA 型 | 値と意味 |
|---|---|---|
| Success | Boolean | 完了した読取りの成否。警告付き成功は True。 |
| PdfPath | String | 検証できた範囲のパス。成功時は正規化済み絶対パス。入口での失敗では空になり得る。 |
| Text | String | ページ本文。PQ は行内の非空白セルを半角空白、行を CRLF で結び、ページ境界に空行を入れる。本文なし・失敗は空文字。 |
| PageCount | Long | エンジンが識別したページ項目数。失敗は 0。物理ページ数との一致は保証外。 |
| RawRows | Variant | ページ行があれば両次元1始まりの2次元 Variant 配列。列1は正の Long のページ番号、列2以降は位置を保った String（空欄は空文字）。ページ行なし・失敗は Empty。 |
| Tables | Collection | 1始まり。各表は両次元1始まりの2次元 Variant 配列で、各セルは String。末尾空列を含む抽出幅を保持し、文字のない表は除く。表なし・失敗は空の Collection。 |
| TableInfo | Collection | Tables と同件数・同順。要素は Dictionary。Id と Name は String、RowCount と ColumnCount は Long で対応する表配列の寸法に一致。失敗は空の Collection。 |
| ErrorCode・ErrorMessage（診断） | String | 主エラーのコードと言語別の説明。成功はどちらも空文字。後処理の追加説明はメッセージに併記する。 |
| Severity（診断） | Long | 0 正常、1 警告付き成功、2 今回の失敗、3 復旧要求。後処理で重要度が上がっても主エラーを保持する。 |
| ErrorStage（診断） | String | 主エラーを記録した工程。通常成功は空文字。 |
| NativeErrorNumber（診断） | Long | 取得できた主エラーの Err.Number。ない場合は 0。 |
| NativeErrorSource・NativeErrorDescription（診断） | String | 保存した Err.Source と Err.Description。ない場合は空文字。 |
| Warnings（診断） | String | 警告なしは空文字。複数は CRLF 区切り。 |
| RecoveryRequired（診断） | Boolean | 今回の Severity が 3 のとき True。 |
| RecoveryScope（診断） | String | 通常は空。WORKBOOK はシート出力を、MODULE_SESSION は両方の読取りを復旧まで制限する。 |
| OutputState（診断） | String | UNTOUCHED（未着手）、WRITING（更新途中）、PUBLISHED（新しい値と管理情報を反映）、ROLLED_BACK（旧値と管理情報を復元）、ROLLBACK_FAILED（復元未確認）。データ API は UNTOUCHED。公開後に終了処理が失敗すれば PUBLISHED と失敗が併存する。 |

データ API は有効な表だけでも成功でき、その場合 Text が空、PageCount が 0、RawRows が Empty になり得る。シート出力にはページ行が必要。失敗時は本文とページ数・配列・各 Collection を上記の空状態に戻す。共通入力の EMPTY_PATH・INVALID_PATH・INVALID_OPTION・INVALID_EXTENSION・FILE_NOT_FOUND、共通の CANCELLED・BUSY 等は同じ意味で使用する。エンジンが報告する資格情報・タイムアウト等の詳細は、それぞれのコード・工程・Native 情報で返す。

エンジンが異なると、同じ PDF でも文字の並び、復元するセル、表の数、ページ数が変わり得る。JS の罫線・座標・結合・領域は追加キーに格納できる。業務マクロが交換時にも使う値は上表のキーから取得する。

## 出力シートの所有範囲

| 言語 | 文字シート | レイアウトシート |
|---|---|---|
| 日本語 | PDF文字 | PDFレイアウト |
| English | PDF Text | PDF Layout |

1. 出力は A1 起点。2行目がタイトル、4行目がファイル名、5～6行目が概要・説明、8行目が見出し、9行目から本文。文字シートは文字・ページ・行・状態の4列。レイアウトはページ別に描画し、8列以上を使う。両出力を更新し、利用者が指定した表示状態を適用する。実行ボタンは生成しない。
2. 各公開シートの `Worksheet.CustomProperties` を列挙し、Name が `PdfReaderPQOutput` の1件から所有範囲を読む。値は `PQP1|TEXT|最終行|4` または `PQP1|LAYOUT|最終行|列数`。キー名は大小文字を区別せず、役割とタグ値は厳密に照合する。行列は1～6桁の半角数字。旧値は見出しのみの8行も許容し、通常は9～100,000行、最大120列・2,000,000セル。シートの実際の行列上限も適用する。
3. 同名の他用途シート・チャート、欠落・重複・不正なタグ、保護された対象は書込前に拒否する。旧矩形 O と新矩形 N を A1 起点で別々に扱う。N から O を除いた部分に値・数式（空文字を返す式を含む）があれば中止。両矩形と交差するテーブル・ピボット、O と N のどちらにも完全には収まらない境界結合も拒否する。
4. 更新・退避・後始末の範囲を O と N の和集合内に限る。O だけに属する余りを消去する。縦長から横長に変わる際、両方の外にある角の値・数式・セル書式・塗り・結合を保持する。行高・列幅は Excel の行・列全体の表示属性。PQ の通常出力は既存のシートオブジェクトを再利用する。
5. PQ の失敗復旧は退避した旧値と所有タグが対象。管理内の式は退避時の値に戻り、JS 独自の結合・罫線・書式まで復元する保証はない。JS は自エンジンの取引中に取得した書式付き退避・復元を維持する。利用者の原本や恒久的な帳票は別シートに保存する。

## JS 実装と交換試験

- JS は公開シートの旧範囲を**書込みの都度、現在の公開シートのタグから**読み直す。PDF 読取りだけの API では内部シートも作成しない。JS のステージ・退避・ライセンス等の内部シートは、独自の所有者・役割を照合して扱う。正規の PQ 公開シートだけが存在する初回も処理できるようにする。内部名の衝突・既存世代の不整合は既存データを保って終了する。
- `_PDFLayoutMeta` の A1:A2 や前回の退避を、新しい実行の旧範囲・復旧元には使わない。内部の作業データは、その回の公開タグと現物から作り直す。PQ を挟んで同じ寸法の別帳票に変わる場合も同じ規則を適用する。表の公開・両タグ・JS 内部情報の更新と失敗時の復元を整合させる。PQ に内部シートを読ませる必要はない。
- 旧 JS 開発版からの初回移行は、元ブックを保存し、複製で必要な業務シート・マクロを確認して新しい出力先を用意する。R4 タグを書き換えて旧シートを採用したり、名前を条件に削除したりしない。
- 日本語同士、英語同士に分け、同一のブック・業務マクロで **PQ → JS → PQ → JS** を実行する。各段階で旧 BAS を取り外し、各1本だけインポート・コンパイルし、無修飾の3関数、両シート、保存・別 Excel での再読込みを確認する。両方向の縦長・横長と同じ寸法の別帳票を使い、外側の値・式・書式・結合、境界結合の拒否、JS の内部退避とエラー後の状態を比較する。受入には両エンジンでの実測が必要。
