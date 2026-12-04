# Compatibility

## Published import files and final validation

The final distribution adds 24 full-line API comments per language to the original accepted implementation. Its executable lines, declarations, string literals and existing comments are identical to the runtime-tested baseline; removal of only the new comment lines reproduces every original source line. The build and package consistency checks were repeated. On Japanese Windows with 64-bit Excel 2024 (16.0.20625.20174), both exact final import files passed all 104 acceptance checks, including observed VBE compilation, actual PDF extraction, sheet updates, error handling, settings and resource cleanup. Excel Quit returned with zero workbooks; an Excel process can remain temporarily. The 32-bit native results below apply to the original comment-free baseline.

| Final import file | SHA-256 |
|---|---|
| `import_cp932/modPdfReaderPQ.bas` | `995c4018b35010f720492c243b18bc5746d32d2c0161e34837ede273715d9fb3` |
| `import_ascii/modPdfReaderPQ.bas` | `a1d7f1754d226a726df96834c0bda308765a4ba843dc6c719e8c15c85fe85fc2` |

The earlier native results and hashes below refer to the original 1,990-line baseline. The final 2,014-line import files were independently retested on 64-bit Excel as described above.

## Requirements

PDF Reader PQ targets desktop Excel for Windows with a working Power Query PDF connector (`Pdf.Tables`), the Microsoft Mashup OLE DB provider used by Excel, and permission to run VBA macros. Power Query's presence alone does not establish that the PDF connector is available.

`Scripting.Dictionary` and `Scripting.FileSystemObject` use late binding. No additional VBA references, external PDF application, or web API are required. The library does not install or replace Office components.

Microsoft reference: [PDF connector](https://learn.microsoft.com/en-us/power-query/connectors/pdf) · [`Pdf.Tables`](https://learn.microsoft.com/en-us/powerquery-m/pdf-tables).

## Current verification status

The following status applies to the rebuild import artifacts listed below, not to the archived R07 series or earlier 64-bit results.

| Environment or check | Status |
|---|---|
| Excel 2024 16.0.20625.20142, 32-bit, Japanese Windows and Japanese Excel | Japanese and English editions passed unmodified BAS import, observed VBE compilation, eight public-API inputs, sheet output, protection/name conflicts, longer/shorter updates, all four visibility combinations, preservation of user shapes and data outside managed ranges, and required settings/resource cleanup. |
| Owner's consecutive-PDF regression on the development environment above | Unmodified Japanese BAS completed two consecutive pairs, four worksheet reads in total, followed by successful data-only reads of both PDFs. English data-only reads also passed. This does not confirm the actual reported failure environment. |
| Japanese/English data contract comparison | All eight public fixture results matched for types, values, array lower bounds, Tables, and TableInfo. Both private owner PDFs also matched across the pre-R1 Japanese baseline, rebuilt Japanese edition, and rebuilt English edition. |
| Focused failure diagnostics | All 15 representative cases and three supporting checks passed (18/18), including parser validation, cancellation, warnings, rollback/recovery scope, critical setting restoration, formula-like text, and explicit compatibility fallback. The diagnostic helper was corrected; the distribution product source is unchanged. |
| Excel 2024 16.0.20625.20174, 64-bit, Japanese Windows and Excel | Each edition passed 104 unmodified-module checks, four consecutive worksheet reads and 14 invoice cases. The eight public and two private data results matched the 32-bit build. |
| Reported failure environment, Excel build 17932.20360 | Not yet verified. This is distinct from the 32-bit development environment above. |
| English Windows or English Excel | Not verified. Testing the English BAS on Japanese Windows/Excel does not establish this. |
| Real UNC share access | Not verified. |
| Other Excel builds, products, or Windows code pages | Not verified. |
| Excel for Mac and Excel for the web | Outside the scope of this Windows VBA/COM implementation. |

| Import artifact | SHA-256 |
|---|---|
| `import_cp932/modPdfReaderPQ.bas` | `a993f8da853045ad1838e7c18b2b835fc19d8f6ff3253c1e0f8e496a8956a344` |
| `import_ascii/modPdfReaderPQ.bas` | `33538ac6964e491dd561bbff1e1ce73c74f845090951854226aaed9f05987967` |

The runtime-tested baseline contains 1,990 lines and 77 procedures; the final distribution contains 2,014 lines and 77 procedures. Product acceptance covers the tested builds. [Validation](VALIDATION.md)

The product uses no Win32 `Declare` statements, native pointers, or handle-size-dependent VBA types. One implementation targets both Office architectures, but source portability does not replace real Excel testing. The rebuild does not require `Worksheet.CommentsThreaded`, per-cell threaded-comment APIs, or ZIP/XML comment inspection.

## Module encoding and language

| File | Purpose | Encoding |
|---|---|---|
| `import_ascii/modPdfReaderPQ.bas` | English VBE import | ASCII, CRLF |
| `import_cp932/modPdfReaderPQ.bas` | Japanese VBE import | CP932, CRLF |
| `source/en/modPdfReaderPQ.bas` | English code review | ASCII, LF |
| `source/modPdfReaderPQ.bas` | Japanese code review | UTF-8, LF |

The Japanese import file is intended for Japanese Windows/VBE. Another system code page can corrupt its Japanese comments, sheet names, and messages. The English ASCII file avoids that source-encoding dependency; runtime compatibility must still be checked separately.

Both editions use Unicode strings for PDF contents and paths. The English source preserves required Japanese provider-error recognition tokens through `ChrW$` expressions. Unrecognized provider messages can use a general failure code.

Both editions define `modPdfReaderPQ` with the same public signatures, result structures, and machine-readable codes. Import only one edition per VBA project. Output sheet names differ between editions; switching does not automatically migrate or delete the other edition's sheets. See [Migration](MIGRATION.en.md).

## Paths, documents, and resource limits

- Accepts local absolute Windows paths and standard UNC paths accessible to Excel and Power Query. Rejects URLs, relative paths, device paths, empty paths, NUL, and line breaks. Network permissions, credentials, and privacy settings remain environment requirements.
- Uses the text and tables identified by Power Query. Image-only scans require a separate OCR step. Password-protected PDFs are unsupported; there is no password argument.
- Reading order, table boundaries, and cross-page grouping depend on the PDF and connector. PageCount counts returned Page items, not a guaranteed physical page count.
- Large or complex PDFs can consume time and memory inside the PDF engine before transfer. Configured result limits do not bound that engine's resource use. In 32-bit Excel, available memory can be exhausted below the configured limits.
- The API does not expose `StartPage`, `EndPage`, or other query options. Source changes require rebuilding and verification in both editions.

See the [API limits](API.md#requirements-and-limits) for exact configured row, column, cell, and text bounds.

## Workbook and execution behavior

Data extraction uses an owned temporary workbook, even when output sheets are not requested. Worksheet output targets `ThisWorkbook` and requires suitable unprotected output sheets and unprotected workbook structure. Matching names without valid ownership metadata are rejected.

Managed output is an A1-based rectangle that includes headings. Updates reuse existing managed Worksheet objects. Expansion checks protect existing values and formulas outside the previous range. Preservation of custom formatting, comments, formulas, and validation inside the managed range is not guaranteed. Backup and rollback cover values and required ownership information, using one separate owned workbook when old output exists.

No run buttons are created or deleted. Ordinary row/column resizing can still affect drawing placement according to Excel's own placement settings.

Calls are synchronous. Status messages change by stage only. `showProgress=False` neither reads nor changes `StatusBar` or `DisplayStatusBar`; it does not disable safe-boundary cancellation. Immediate Esc response during synchronous PQ refresh is not guaranteed. Writing, rollback, and critical cleanup suppress cancellation. A process crash or forced termination is outside the rollback guarantee.

Recovery failures restrict the affected API scope; see [Errors and recovery](ERRORS.en.md). Normal use after manual import does not require programmatic VBA-project access. Development runners require that access for automated import and do not change Trust Center settings.
