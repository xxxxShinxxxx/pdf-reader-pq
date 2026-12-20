# PDF Reader PQ 2.0.1

Windows版ExcelのPower QueryとPDFコネクタを使います。Microsoft Mashup OLE DB Providerが必要です。まずは列の境界がはっきりした表で、見出しと金額が同じ列に並ぶか試してください。

Windows版Excel 2024 日本語32bitで、日英両BASの変更箇所を確認しました。この版の64bit環境は未確認です。

ブックのコピーに `BAS/modPdfReaderPQ_2.0.1_ja.bas` または英語版を1本だけインポートしてください。既存のReaderはコピー側で取り外します。スキャン画像の文字認識には対応していません。

## 1.xから移行するとき

|従来の処理|2.xでの書き方|
|---|---|
|PDF_ReadTextFromPath(path)|Set r = PDF_Read(path)|
|PDF_ReadAndWrite|Set r = PDF_Import(path)|
|PDF_ReadText の成否判定|Set r = PDF_Import() の後、r が Nothing でないことを確認して r("Success") を参照|

旧関数の別名はありません。引数を省略した場合の出力先はファイル選択直前のアクティブブックです。マクロを保存したブックに固定するには `outputWorkbook:=ThisWorkbook` を指定します。


## 最初の取り込み

VBEの「ファイルのインポート」でBASを取り込み、別の標準モジュールに次のコードを貼って実行します。PDFを選ぶと「明細」に出力し、同名シートがあれば連番を付けます。

```vb
Public Sub ImportDetails()
    Dim r As Object
    Set r = PDF_Import(outputMode:=PDF_OUTPUT_CELLS, _
                       outputWorkbook:=ThisWorkbook, _
                       sheetName:="明細", numberIfExists:=True)
    If r Is Nothing Then Exit Sub
    If r("WriteSucceeded") Then Debug.Print r("SheetName")
    If Not r("Success") Then Debug.Print r("ErrorCode"), r("ErrorMessage")
End Sub
```

[関数一覧とエラー処理](API.ja.md) · [English API guide](API.md) · [Third-party notices](THIRD_PARTY_NOTICES.md)

## English

Import one module from BAS ending in `_en.bas` into a copy of a macro-enabled workbook. Remove the previous reader first. Use Windows Excel with Power Query, its PDF connector and Mashup OLE DB provider. Call `PDF_Import(outputWorkbook:=ThisWorkbook)` from a separate VBA module using the Call statement. Review the API guide before migrating from 1.x.
