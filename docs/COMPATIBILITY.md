# Compatibility

## Requirements

PDF Reader PQ requires desktop Excel for Windows with a working Power Query PDF connector (`Pdf.Tables`), the Microsoft Mashup OLE DB provider, and permission to run VBA macros. The presence of Power Query alone does not guarantee PDF connector availability.

The module uses late binding for `Scripting.Dictionary` and `Scripting.FileSystemObject`. No additional VBA references, external PDF application, or web API are required.

- Microsoft reference: [PDF connector](https://learn.microsoft.com/en-us/power-query/connectors/pdf) · [Pdf.Tables](https://learn.microsoft.com/en-us/powerquery-m/pdf-tables)

## Tested environments

| Environment | Verification |
|---|---|
| Excel 2024 for Windows, 32-bit (16.0.20625.20142), Japanese Windows/Excel | Both editions verified; the final distribution differs from the tested module only in API documentation comments. |
| Excel 2024 for Windows, 64-bit (16.0.20625.20174), Japanese Windows/Excel | Both final import files verified. |
| Other Excel builds (including 16.0.17932.20360), English Windows/Excel, real UNC network shares | Not verified. |
| Excel for Mac / Excel for the web | Not supported by this Windows VBA/COM implementation. |

No Win32 API declarations or pointer-size-dependent VBA types are used. See [Validation](VALIDATION.md) for verification scope and import file identities.

## Module encoding

| File | Purpose | Encoding |
|---|---|---|
| `import_ascii/modPdfReaderPQ.bas` | English VBE import | ASCII, CRLF |
| `import_cp932/modPdfReaderPQ.bas` | Japanese VBE import | CP932, CRLF |
| `source/en/modPdfReaderPQ.bas` | English review source | ASCII, LF |
| `source/modPdfReaderPQ.bas` | Japanese review source | UTF-8, LF |

Import only one language edition. Both use the same public API and machine-readable error codes; their worksheet names and messages differ. Japanese import requires a compatible code page. For existing installations, see [Migration](MIGRATION.en.md).

## PDFs, paths, and limits

- Text-based PDFs are supported through Power Query. Image-only scanned PDFs require separate OCR; password-protected PDFs are not supported.
- Use absolute Windows file paths. Accessible standard UNC paths are accepted by the API, subject to network permissions and Power Query configuration; real UNC use has not been verified. Relative paths, URLs, and device paths are not supported.
- Reading order, table boundaries, cross-page grouping, and extracted page counts depend on the PDF and connector. `PageCount` is the count of returned Page items, not necessarily the physical page count.
- Complex PDFs may consume significant time and memory before result transfer. Configured output limits do not bound the PDF engine's resource use, especially in 32-bit Excel.
- The API does not expose page-range or table-detection options. See the [API reference](API.md#requirements-and-limits) for exact result limits.

## Worksheet output and execution

PDF extraction uses an owned temporary workbook. Worksheet output targets `ThisWorkbook` and requires unprotected output sheets and workbook structure. Same-name sheets without valid ownership metadata are rejected.

The generated sheets' managed ranges are refreshed on each read. Keep reports, formulas, annotations, and custom formatting on separate sheets. Rollback covers values and required ownership information, not arbitrary custom formatting or formulas. Expansion checks protect values and formulas outside the previous managed range.

Calls are synchronous. Immediate Esc cancellation during Power Query refresh is not guaranteed. `showProgress=False` leaves the status bar settings untouched. Critical cleanup or recovery failures may restrict subsequent calls; see [Errors and recovery](ERRORS.en.md) before retrying. A process crash or forced termination is outside the rollback guarantee.
