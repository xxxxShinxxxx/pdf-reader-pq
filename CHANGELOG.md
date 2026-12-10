# Changelog

## 1.0.3

- Separately managed Common 1.0.2 foundation with the pre-split PQ 1.03 behavior and public API retained.
- Japanese and English BAS verified on 32-bit and 64-bit Windows Excel in Japanese Office.
- Some layout blanks differ from 1.00 (empty cells rather than zero-length strings); the internal version label remains 1.03.

Back up the workbook and replace the existing reader with one BAS in the same language. Common is included. Requires a working Power Query PDF connector and Mashup OLE DB provider. OCR and password-protected PDFs are unsupported. English Office is unverified; compatibility or faster performance in every environment is not guaranteed.

## 1.0.3（日本語）

- Common 1.0.2とPQエンジンを独立管理する構成に整理し、分離前のPQ 1.03の機能・公開APIを維持しました。
- 日本語版・英語版BASを32bit・64bit Excelの日本語Office環境で検証しました。
- 旧版1.00からは一部のレイアウト空欄が未入力セル（Empty）に変わります。内部版表示は1.03のままです。

既存ブックをバックアップし、旧モジュールを取り外して同じ言語のBASを1本インポートしてください。Commonの追加インポートは不要です。

Windows版ExcelのPower Query PDFコネクタとMashup OLE DBプロバイダーが必要です。画像のみのPDFのOCRやパスワード付きPDFは対象外です。英語Officeは未検証で、すべての環境での動作や高速化を保証するものではありません。


## 1.00

Initial release of PDF Reader PQ for Excel VBA.

- Read PDF text, page rows, and tables using Power Query.
- Provide worksheet output and a data-only Dictionary API.
- Return structured error and recovery information.
- Support Japanese and English single-module imports for Windows Excel.
- Include sample PDFs, an invoice extraction example, and API documentation.

[Compatibility](docs/COMPATIBILITY.md) · [API Reference](docs/API.md)
