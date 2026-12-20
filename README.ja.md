# PDF Reader PQ

## 2.0.1 で PDF を取り込む

Windows 版 Excel と Power Query と PDF コネクタ、Microsoft Mashup OLE DB Providerを使用します。ブックのコピーに [日本語版の標準モジュール](v2.0.1/BAS/modPdfReaderPQ_2.0.1_ja.bas) を取り込んで、別の標準モジュールから次の1行を実行すると、ファイルを選んで新しいシートに出力できます。

```vb
Call PDF_Import()
```

本文だけを使う場合は `Set r = PDF_Read(path)` で結果を受け取れます。[API と戻り値](v2.0.1/API.ja.md) · [1.x からの移行](v2.0.1/README.md) · [第三者の権利表示](v2.0.1/THIRD_PARTY_NOTICES.md)

1.x のモジュールはコピー側で先に取り外してください。旧版の `PDF_ReadText` は `PDF_Import` に変わり、戻り値は Dictionary です。日本語版は Excel 2024 の 64bit 環境でもサンプルの取り込みと検索を確認しました。全機能の検証は完了していません。

## 1.x のファイルと使い方

以下は旧版の記録です。2.0.1 のファイルとチェックサムは [v2.0.1](v2.0.1/) にまとめています。


- Common 1.0.2とPQエンジンを独立管理する構成に整理し、分離前のPQ 1.03の機能・公開APIを維持しました。
- 日本語版・英語版BASを32bit・64bit Excelの日本語Office環境で検証しました。
- 旧版1.00からは一部のレイアウト空欄が未入力セル（Empty）に変わります。内部版表示は1.03のままです。

既存ブックをバックアップし、旧モジュールを取り外して同じ言語のBASを1本インポートしてください。Commonの追加インポートは不要です。

Windows版ExcelのPower Query PDFコネクタとMashup OLE DBプロバイダーが必要です。画像のみのPDFのOCRやパスワード付きPDFは対象外です。英語Officeは未検証で、すべての環境での動作や高速化を保証するものではありません。

[Release downloads](https://github.com/xxxxShinxxxx/pdf-reader-pq/releases)


Excel VBAからPDFの文字と表を取得するライブラリです。ExcelのPower Queryを利用し、BASファイル1つで既存のマクロに組み込めます。

[English](README.md) · [APIリファレンス](docs/API.ja.md) · [使用例](examples/README.md)

## 特徴

- PDFの本文、ページ別データ、表を取得
- Excelシートへの出力と、VBAへのデータ返却に対応
- 外部PDFソフト、追加のVBA参照設定、Web APIは不要
- エラー情報を呼び出し元で取得可能
- Windows版Excelの32bit・64bit向け、日本語版・英語版を用意

## 導入方法

1. [日本語版 BAS](import_cp932/modPdfReaderPQ.bas) または [英語版 BAS](import_ascii/modPdfReaderPQ.bas) を開き、**Download raw file**でダウンロードします。
2. ExcelでAlt + F11を押し、VBEを開きます。
3. ［ファイル］→［ファイルのインポート］でダウンロードしたBASを取り込みます。
4. ブックをマクロ有効ブック（`.xlsm`）として保存します。

日本語Windows/VBEでは日本語版（CP932）を利用できます。それ以外の文字コード環境では英語版（ASCII）を推奨します。同じVBAプロジェクトには、どちらか一方だけを取り込んでください。

## 使用例

### 1. PDFを選択してExcelシートに出力する

別の標準モジュールに次のコードを書き、実行します。

```vb
Sub ReadPDF()
    Debug.Print PDF_ReadText()
End Sub
```

PDFの選択ダイアログが開き、`PDF文字`と`PDFレイアウト`に抽出結果が出力されます。ファイルパスを引数で指定することもできます。

初回公開時の出力例：

![PDF文字シートの出力例](docs/images/text-output.png)

[レイアウト出力例](docs/images/layout-output.png) · [表データの出力例](docs/images/table-output.en.png)

出力先はBASを取り込んだ`ThisWorkbook`です。出力シートの管理範囲は読取りごとに更新されるため、独自の帳票や数式は別シートに保存してください。`False`が返った場合は`PDF_GetLastError`で診断情報を取得できます。

### 2. 自作マクロでPDFのデータを利用する

[サンプルPDF](examples/fixtures/invoice_valid.pdf) を保存したExcelブックと同じローカルフォルダに置きます。

```vb
Sub ExtractPDF()
    Dim result As Object
    Dim tables As Collection
    Dim firstTable As Variant

    Set result = PDF_ReadTextFromPath( _
        ThisWorkbook.Path & "\invoice_valid.pdf", False)

    If result Is Nothing Then Exit Sub
    If Not result("Success") Then
        Debug.Print result("ErrorCode"), result("ErrorMessage")
        Exit Sub
    End If

    Debug.Print result("Text")
    Set tables = result("Tables")

    If tables.Count > 0 Then
        firstTable = tables(1)
        Debug.Print firstTable(1, 1)
    End If
End Sub
```

VBEのイミディエイトウィンドウ（Ctrl + G）で結果を確認できます。この方法では出力シートを作成・更新せず、本文や表のデータを取得できます。請求書の項目抽出など、帳票処理への組み込み例は[サンプル](examples/README.md)を参照してください。

## API

| 関数 | 用途 |
|---|---|
| `PDF_ReadText` | PDFを選択またはパスで指定し、シートに出力 |
| `PDF_ReadTextFromPath` | 本文・ページ行・表・メタデータをDictionaryで取得 |
| `PDF_GetLastError` | 直近の診断情報を取得 |

データ取得APIの主な戻り値は`Text`（本文）、`RawRows`（ページ行）、`Tables`（2次元配列のCollection）、`TableInfo`（表情報）です。各関数の引数と戻り値は[APIリファレンス](docs/API.ja.md)に掲載しています。

## 動作環境と注意点

- Power QueryのPDFコネクタとMashup OLE DBプロバイダーが利用できるWindows版Excelが必要です。Excel 2024の32bit・64bit環境で動作確認しています。
- 画像のみのスキャンPDF（OCR）やパスワード付きPDFには対応していません。
- 抽出結果はPower QueryとPDFの構造に依存します。PDFの見た目や読み順を完全に再現するものではありません。
- 大きなPDFの処理には時間やメモリを要することがあります。

[対応環境・制限の詳細](docs/COMPATIBILITY.md) · [エラーと復旧](docs/ERRORS.ja.md) · [変更履歴](CHANGELOG.md)

## ライセンス

[MIT License](LICENSE) · Copyright (c) 2026 Shin · [第三者ライセンス通知](THIRD_PARTY_NOTICES.md)
