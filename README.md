# PDF Reader PQ

## Import a PDF with 2.0.1

Use desktop Excel on Windows with Power Query, its PDF connector and the Microsoft Mashup OLE DB provider. Import [the English module](v2.0.1/BAS/modPdfReaderPQ_2.0.1_en.bas) into a copy of your macro-enabled workbook. Run this line from a separate module to choose a PDF and write the results to a new sheet.

```vb
Call PDF_Import()
```

For text only, use `Set r = PDF_Read(path)`. See the [API](v2.0.1/API.md), [migration notes](v2.0.1/README.md) and [third-party notices](v2.0.1/THIRD_PARTY_NOTICES.md). Remove the old reader from the copy first. The former `PDF_ReadText` is now `PDF_Import` and returns a Dictionary.

## 1.x files and usage

The following documentation covers 1.x. For the current modules and checksums, use [v2.0.1](v2.0.1/).


- Separately managed Common 1.0.2 foundation with the pre-split PQ 1.03 behavior and public API retained.
- Japanese and English BAS verified on 32-bit and 64-bit Windows Excel in Japanese Office.
- Some layout blanks differ from 1.00 (empty cells rather than zero-length strings); the internal version label remains 1.03.

Back up the workbook and replace the existing reader with one BAS in the same language. Common is included. Requires a working Power Query PDF connector and Mashup OLE DB provider. OCR and password-protected PDFs are unsupported. English Office is unverified; compatibility or faster performance in every environment is not guaranteed.

[Release downloads](https://github.com/xxxxShinxxxx/pdf-reader-pq/releases)


Extract text and tables from PDFs in Excel VBA using Power Query. Import a single BAS module and use PDF extraction in your own macros.

[日本語](README.ja.md) · [API Reference](docs/API.md) · [Examples](examples/README.md)

## Features

- Extract text, page rows, and tables from PDFs
- Write results to worksheets or return data directly to VBA
- No external PDF software, additional VBA references, or web API required
- Return error information to the calling macro
- Designed for 32-bit and 64-bit Excel on Windows, with English and Japanese editions

## Installation

1. Open the [English BAS](import_ascii/modPdfReaderPQ.bas) or [Japanese BAS](import_cp932/modPdfReaderPQ.bas) and select **Download raw file**.
2. Open the VBA editor in Excel with Alt + F11.
3. Select File > Import File and import the downloaded BAS.
4. Save your workbook as an Excel Macro-Enabled Workbook (`.xlsm`).

The English edition uses ASCII; the Japanese edition uses CP932 for Japanese Windows/VBE. Import only one edition into each VBA project.

## Examples

### 1. Select a PDF and write the results to worksheets

Add the following code to a separate standard module and run it.

```vb
Sub ReadPDF()
    Debug.Print PDF_ReadText()
End Sub
```

Select a PDF in the file picker. The results appear on the `PDF Text` and `PDF Layout` worksheets. You can also pass a file path directly.

Example output from the original release:

![PDF Text worksheet example](docs/images/text-output.en.png)

[Layout output](docs/images/layout-output.en.png) · [Table output](docs/images/table-output.en.png)

Output goes to `ThisWorkbook`, which contains the imported module. The managed output areas are refreshed on every read, so keep custom reports and formulas on separate worksheets. If the function returns `False`, use `PDF_GetLastError` to retrieve diagnostic information.

### 2. Extract PDF data for your own macros

Save the [sample PDF](examples/fixtures/invoice_valid.pdf) in the same local folder as your saved Excel workbook.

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

Open the Immediate window in the VBA editor (Ctrl + G) to see the results. The data API does not create or update output worksheets. See the [invoice example](examples/README.md) for a practical integration.

## API

| Function | Purpose |
|---|---|
| `PDF_ReadText` | Select a PDF or supply its path and write the results to worksheets |
| `PDF_ReadTextFromPath` | Return text, page rows, tables, and metadata in a Dictionary |
| `PDF_GetLastError` | Retrieve diagnostics for the most recent accepted call |

The data API returns `Text` (text), `RawRows` (page rows), `Tables` (a Collection of 2D arrays), and `TableInfo` (table metadata), among other keys. See the [API Reference](docs/API.md) for parameters and return values.

## Requirements and limitations

- Desktop Excel for Windows with a working Power Query PDF connector and Mashup OLE DB provider is required. Tested on 32-bit and 64-bit Excel 2024.
- Image-only scanned PDFs (OCR) and password-protected PDFs are not supported.
- Extraction depends on Power Query and the PDF structure. Exact visual layout and reading order are not guaranteed.
- Large PDFs may require substantial time and memory.

[Compatibility and limits](docs/COMPATIBILITY.md) · [Errors and recovery](docs/ERRORS.en.md) · [Changelog](CHANGELOG.md)

## License

[MIT License](LICENSE) · Copyright (c) 2026 Shin · [Third-party notices](THIRD_PARTY_NOTICES.md)
