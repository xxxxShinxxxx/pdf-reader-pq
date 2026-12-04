# PDF Reader PQ

Extract text and tables from PDFs in Excel VBA using Power Query. Import a single BAS module and integrate PDF extraction into your own macros.

[日本語](README.ja.md) · [API Reference](docs/API.md) · [Examples](examples/README.md)

Version 1.00. See [Compatibility](docs/COMPATIBILITY.md) for tested Excel builds and the scope of verification.

## Features

- Single BAS module
- No additional VBA references, external PDF software, or web APIs
- Extract text, page data, tables, and metadata
- Optional worksheet output with managed ranges and value rollback
- Shared error handling with severity and recovery information
- English and Japanese editions generated from common logic

## Output examples

These images show the current module reading the synthetic `tests/fixtures/normal.pdf`. They were rendered from Excel's standard PDF export.

![Text output](docs/images/text-output.en.png)

[Page layout output](docs/images/layout-output.en.png) · [Tables(1) displayed by an example caller](docs/images/table-output.en.png)

## Installation

1. Open the [English BAS](import_ascii/modPdfReaderPQ.bas) or [Japanese BAS](import_cp932/modPdfReaderPQ.bas) and select **Download raw file**.
2. Press **Alt + F11** in Excel.
3. Select File > Import File and import the module.
4. Save your workbook as `.xlsm`.

Import only one language edition per VBA project. The Japanese BAS is CP932 for Japanese Windows/VBE. Build tools and development test runners are not needed for installation. For an existing installation, follow the [migration guide](docs/MIGRATION.en.md).

## Usage

### Select a PDF and display the results

```vb
Sub ReadPDF()
    Dim diagnostic As Object
    If modPdfReaderPQ.PDF_ReadText() Then Exit Sub

    Set diagnostic = modPdfReaderPQ.PDF_GetLastError()
    If diagnostic Is Nothing Then
        Debug.Print "Diagnostic information could not be created."
        Exit Sub
    End If
    Debug.Print diagnostic("Severity"), diagnostic("ErrorCode"), diagnostic("ErrorMessage")
End Sub
```

Output goes to `ThisWorkbook`, which contains the module. Generated sheets are dedicated output areas: headings and managed cells are refreshed on each read. Keep custom reports and annotations on separate sheets. No run button is generated, and failures are returned to the caller without an API error MsgBox.

### Extract data for your own macros

```vb
Sub ExtractPDF()
    Dim result As Object

    Set result = modPdfReaderPQ.PDF_ReadTextFromPath( _
        ThisWorkbook.Path & "\invoice_valid.pdf", False)

    If result Is Nothing Then
        Debug.Print "The result object could not be created."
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

Save the [sample PDF](examples/fixtures/invoice_valid.pdf) in the same local folder as your saved workbook. Press Ctrl+G in the VBE to view the results. The data API does not update output sheets. Its `False` progress argument leaves both `StatusBar` and `DisplayStatusBar` untouched.

## API

| Function | Description |
|---|---|
| `PDF_ReadText` | Select a PDF or use a supplied path and populate output sheets |
| `PDF_ReadTextFromPath` | Retrieve text, tables, and metadata |
| `PDF_GetLastError` | Retrieve diagnostics, severity, and recovery information |

Each public function also includes inline help in its BAS module. See the [API Reference](docs/API.md) and [Errors and recovery](docs/ERRORS.en.md). A failed call can leave committed output when critical cleanup fails; inspect `OutputState` and `RecoveryScope` before retrying.

## Requirements and limitations

- Desktop Excel for Windows with a working Power Query PDF connector and Mashup OLE DB provider; VBA macros must be permitted.
- The original Japanese and English baseline passed 104 acceptance checks each in Japanese Excel 2024 on Windows, on both 32-bit build 16.0.20625.20142 and 64-bit build 16.0.20625.20174. Both editions completed four consecutive worksheet reads of the two regression PDFs on 64-bit Excel. The final BAS files also passed all 104 checks each on the same 64-bit build after inline API documentation was added. The reported 32-bit build 16.0.17932.20360 remains unverified.
- Stage messages only; no status animation. Immediate Esc cancellation during synchronous Power Query execution is not guaranteed.
- No OCR or password-protected PDF support. Extraction quality and table structure depend on the PDF and Power Query; no exact geometry reconstruction.
- Configured size limits do not guarantee available memory, particularly in 32-bit Excel.

[Compatibility and verification scope](docs/COMPATIBILITY.md) · [Changelog](CHANGELOG.md)

## License

[MIT License](LICENSE) · Copyright (c) 2026 Shin · [Third-party notices](THIRD_PARTY_NOTICES.md)
