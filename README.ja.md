# PDF Reader PQ

Excel VBAからPDFの文字と表を読み取るライブラリです。Power Queryを利用し、BASファイル1つで自作マクロに組み込めます。

[English](README.md) · [APIリファレンス](docs/API.ja.md) · [使用例](examples/README.md)

バージョン1.00。試験済みのExcelビルドと検証範囲は[対応環境](docs/COMPATIBILITY.md)を参照してください。

## 特徴

- BASファイル1つで導入
- 追加のVBA参照設定・外部PDFソフト・Web API不要
- PDFの本文・ページ別データ・表・メタデータを取得
- 管理範囲を定めたシート出力と、書込み失敗時の値の復元
- 重要度と復旧情報を返す共通エラー処理
- 共通ロジックから生成する日本語版・英語版

## 出力例

同梱の合成PDF `tests/fixtures/normal.pdf` を現行BASで読み取り、Excelの標準PDF出力を画像化したものです。

![本文出力](docs/images/text-output.png)

[ページ別のレイアウト出力](docs/images/layout-output.png) · [呼出し側でTables(1)を表示した例](docs/images/table-output.en.png)

## 導入方法

1. [日本語版 BAS](import_cp932/modPdfReaderPQ.bas)または[英語版 BAS](import_ascii/modPdfReaderPQ.bas)を開き、**Download raw file**で取得します。
2. Excelで **Alt + F11** を押します。
3. ［ファイル］→［ファイルのインポート］からBASを取り込みます。
4. Excelブックを`.xlsm`形式で保存します。

同一VBAプロジェクトには、どちらか一方の言語版を取り込んでください。日本語版は日本語Windows/VBE向けのCP932です。ビルドツールや開発用試験runnerの導入は不要です。旧版を利用している場合は[移行手順](docs/MIGRATION.ja.md)を参照してください。

## 使用方法

### PDFを選択してシートに出力

```vb
Sub ReadPDF()
    Dim diagnostic As Object
    If modPdfReaderPQ.PDF_ReadText() Then Exit Sub

    Set diagnostic = modPdfReaderPQ.PDF_GetLastError()
    If diagnostic Is Nothing Then
        Debug.Print "診断情報を取得できませんでした。"
        Exit Sub
    End If
    Debug.Print diagnostic("Severity"), diagnostic("ErrorCode"), diagnostic("ErrorMessage")
End Sub
```

出力先は、BASを取り込んだ`ThisWorkbook`です。生成シートは出力専用で、見出しと管理範囲内のセルを読取りのたびに更新します。独自帳票や注釈は別シートへ保存してください。実行ボタンは生成せず、失敗時はAPI内部のエラーMsgBoxを表示せずに呼出し元へ返します。

### 自作マクロで抽出結果を利用

```vb
Sub ExtractPDF()
    Dim result As Object

    Set result = modPdfReaderPQ.PDF_ReadTextFromPath( _
        ThisWorkbook.Path & "\invoice_valid.pdf", False)

    If result Is Nothing Then
        Debug.Print "結果オブジェクトを取得できませんでした。"
        Exit Sub
    End If
    If result("Success") Then
        Debug.Print result("Text")
        Debug.Print result("Tables").Count
        If Len(CStr(result("Warnings"))) > 0 Then Debug.Print result("Warnings")
    Else
        Debug.Print result("Severity"), result("ErrorCode"), result("ErrorMessage")
    End If
End Sub
```

[サンプルPDF](examples/fixtures/invoice_valid.pdf)を保存済みブックと同じローカルフォルダに置いて試してください。VBEでCtrl+Gを押すと結果を確認できます。データAPIは出力シートを変更しません。例の進捗指定`False`では、`StatusBar`と`DisplayStatusBar`を操作しません。

## API

各公開関数の直前にも、引数・戻り値・注意点の説明を記載しています。

| 関数 | 用途 |
|---|---|
| `PDF_ReadText` | PDFの選択、またはパス指定によるシート出力 |
| `PDF_ReadTextFromPath` | 本文・表・メタデータの取得 |
| `PDF_GetLastError` | 重要度・復旧情報を含む診断の取得 |

詳しくは[APIリファレンス](docs/API.ja.md)と[エラー・復旧手順](docs/ERRORS.ja.md)を参照してください。重要な終了処理に失敗した場合は、出力が完了していても失敗を返します。再実行前に`OutputState`と`RecoveryScope`を確認してください。

## 動作環境・制限

- Power Query PDFコネクタとMashup OLE DB providerが利用できるWindows版Excel。VBAマクロの実行許可が必要です。
- 実機試験済みの基準版（説明コメント追加前）：日本語Windows上のExcel 2024で、32bitの16.0.20625.20142、64bitの16.0.20625.20174ともに、日本語版・英語版が各104項目に合格しました。64bitでは問題の2つのPDFを各版で4回連続でシートに読み取れました。以前不具合が報告された32bitの16.0.17932.20360は未検証です。 最終配布BASも説明コメント追加後に同じ64bit環境で日英各104項目に合格しました。
- ステータスは工程だけを表示し、アニメーションはありません。Power Query同期実行中の即時Esc中断は保証しません。
- OCR・パスワード付きPDFには非対応です。抽出精度や表構造はPDFとPower Queryに依存し、原本の配置は厳密には再現しません。
- 設定した容量上限までの処理成功を保証するものではありません。特に32bitではメモリ等の制約を受けます。

[対応環境・検証範囲の詳細](docs/COMPATIBILITY.md) · [変更履歴](CHANGELOG.md)

## ライセンス

[MIT License](LICENSE) · Copyright (c) 2026 Shin · [第三者ライセンス通知](THIRD_PARTY_NOTICES.md)
