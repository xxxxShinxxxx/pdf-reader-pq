# PDF Reader PQ 1.0.3 API

[日本語](API.ja.md) · [Errors and recovery](ERRORS.en.md) · [Migration](MIGRATION.en.md)

PDF Reader PQ is a VBA library that uses Power Query `Pdf.Tables` in Windows Excel. It is distributed as one standard BAS module and requires no additional VBA references. Import either the Japanese edition or the English edition into a VBA project, not both.

See [Compatibility](COMPATIBILITY.md) for supported environments and limitations.

## Calling from a workbook that may change engines

To use the same workbook with a compatible reader in the same language, call `PDF_ReadText`, `PDF_ReadTextFromPath`, and `PDF_GetLastError` without a module qualifier. Import one reader BAS at a time. PQ uses `modPdfReaderPQ` and the JS edition uses `modPdfReaderJS`. A qualified call or an `Application.Run` string containing the old module name must be updated when swapping. Same-language swaps with JS 1.0.4 have been verified; identical extraction results are not guaranteed.

```vb
ok = PDF_ReadText(pdfPath)
Set result = PDF_ReadTextFromPath(pdfPath)
Set diagnostic = PDF_GetLastError()
```

[Shared contract and replacement tests (Japanese)](COMMON_CONTRACT.ja.md)

## 1. Write to worksheets

```vb
Public Function PDF_ReadText( _
    Optional ByVal pdfPath As Variant, _
    Optional ByVal showText As Variant, _
    Optional ByVal showLayout As Variant) As Boolean
```

| Argument | Meaning |
|---|---|
| `pdfPath` | Absolute PDF path. Omit it to open the file picker. Accepts a String or a single-cell Range containing a String. An explicitly empty string fails without opening the picker. |
| `showText` | Show the text sheet. Defaults to `True`. Accepts a Boolean or a single cell containing a Boolean; do not pass the string `"True"` or the number `1`. |
| `showLayout` | Show the layout sheet. Uses the same type and default as `showText`. |

Returns `True` after reading, required output, and critical cleanup complete. Optional appearance or display warnings still permit `True`. Cancellation or failure returns `False`; use `PDF_GetLastError` for details.

Output goes to **`ThisWorkbook`**, the workbook containing the imported BAS. The active workbook is not used to select the output target. The library does not save the workbook automatically.

| Edition | Text sheet | Layout sheet |
|---|---|---|
| Japanese | `PDF文字` | `PDFレイアウト` |
| English | `PDF Text` | `PDF Layout` |

Both outputs are updated even when hidden. Hiding both requires another visible sheet in the same workbook. An unrelated sheet with an output name, or a protected output target, causes failure without being overwritten.

```vb
Public Sub ReadPdfToSheets()
    Dim ok As Boolean
    Dim diagnostic As Object

    ok = PDF_ReadText("C:\PDF\sample.pdf", True, True)
    Set diagnostic = PDF_GetLastError()
    If diagnostic Is Nothing Then
        Debug.Print "Diagnostic information could not be created."
        Exit Sub
    End If

    Debug.Print ok, diagnostic("Severity"), diagnostic("OutputState")
    If Not ok Then
        Debug.Print diagnostic("ErrorCode"), diagnostic("ErrorMessage")
        Exit Sub
    End If
    If Len(CStr(diagnostic("Warnings"))) > 0 Then Debug.Print diagnostic("Warnings")
End Sub
```

Use `ok = PDF_ReadText()` to select a PDF. Call these functions from VBA macros; they cannot run as worksheet cell formulas.

## 2. Retrieve data without worksheet output

```vb
Public Function PDF_ReadTextFromPath( _
    ByVal pdfPath As String, _
    Optional ByVal showProgress As Boolean = True) As Object
```

Returns a late-bound Dictionary without creating or updating output sheets. `pdfPath` is required. With `showProgress=False`, the library neither reads nor writes `StatusBar` or `DisplayStatusBar`. Cancellation handling is independent of that display option.

### The existing nine keys

| Key | Type | Meaning |
|---|---|---|
| `Success` | Boolean | `True` when the required work completes. |
| `ErrorCode` | String | Failure code; empty on success. |
| `ErrorMessage` | String | Human-readable explanation; empty on success. Localized by edition. |
| `PdfPath` | String | On success, the validated, normalized absolute path. On failure, the path as far as validation reached; it can be empty for an entry rejection. Exact input spelling is not guaranteed. |
| `Text` | String | Text assembled from PQ Page items. Nonblank cell strings are joined with spaces within a line; lines use line breaks. The result may exceed one Excel cell's capacity. |
| `PageCount` | Long | Number of distinct Page items returned by PQ. It does not guarantee the physical page count of the PDF. |
| `RawRows` | Empty or a two-dimensional Variant array | Page rows, with both dimensions starting at 1. Column 1 contains a Long page number; subsequent columns contain Strings. Empty when there are no Page items. |
| `Tables` | Collection | Each item is a two-dimensional Variant array with both dimensions starting at 1 and String cell values. Original column counts and trailing empty columns are retained. Tables without text are omitted. |
| `TableInfo` | Collection | Dictionaries in the same order and count as `Tables`, with the structure below. |

`TableInfo(i)` describes `Tables(i)`. Collection indices also start at 1.

| TableInfo key | Type | Meaning |
|---|---|---|
| `Id` | String | Table identifier. |
| `Name` | String | Table name returned by PQ. |
| `RowCount` | Long | Number of rows in the corresponding table array. |
| `ColumnCount` | Long | Number of columns in the corresponding table array. |

The data API can succeed when a PDF yields usable tables but no page text. `Text` can then be empty, `PageCount` can be 0, and `RawRows` can be Empty. The worksheet API requires page text data.

On failure, `Text=""`, `PageCount=0`, `RawRows=Empty`, and `Tables` and `TableInfo` are empty Collections. Partial extraction is not returned as successful data. If the Dictionary itself cannot be created, the API can return `Nothing`.

### Nine additional diagnostic keys

| Key | Type | Meaning |
|---|---|---|
| `Severity` | Long | 0: normal; 1: success with warnings; 2: this call failed; 3: recovery required. |
| `ErrorStage` | String | Stage of the primary error; diagnostic information separate from display text. |
| `NativeErrorNumber` | Long | Captured original Err.Number of the primary error, or 0 when not applicable. |
| `NativeErrorSource` | String | Original Err.Source. |
| `NativeErrorDescription` | String | Original Err.Description. |
| `Warnings` | String | Warning explanations separated by line breaks. It is not a Collection. |
| `RecoveryRequired` | Boolean | `True` when this call's result has Severity 3. |
| `RecoveryScope` | String | Empty, `WORKBOOK`, or `MODULE_SESSION`; see [errors and recovery](ERRORS.en.md). |
| `OutputState` | String | Worksheet output state; normally `UNTOUCHED` for the data API. |

Access keys by name. Do not depend on the Dictionary's key count or enumeration order.

```vb
Public Sub ReadPdfAsData()
    Dim result As Object
    Dim tables As Collection, metadata As Collection
    Dim rows As Variant, table As Variant
    Dim info As Object

    Set result = PDF_ReadTextFromPath("C:\PDF\sample.pdf", False)
    If result Is Nothing Then
        Debug.Print "The result object could not be created."
        Exit Sub
    End If
    If Not CBool(result("Success")) Then
        Debug.Print result("Severity"), result("ErrorCode"), result("ErrorMessage")
        Exit Sub
    End If

    Debug.Print result("PageCount"), Len(CStr(result("Text")))
    If Not IsEmpty(result("RawRows")) Then
        rows = result("RawRows")
        Debug.Print UBound(rows, 1), UBound(rows, 2), rows(1, 1)
    End If
    Set tables = result("Tables")
    Set metadata = result("TableInfo")
    If tables.Count > 0 Then
        table = tables(1)
        Set info = metadata(1)
        Debug.Print info("Id"), info("RowCount"), info("ColumnCount")
        Debug.Print table(1, 1)
    End If
End Sub
```

The data API returns formula-like strings as data. If your code writes them to cells, apply text formatting and suitable string escaping, such as a leading apostrophe, to prevent formula interpretation. The library also does not promise that the entire `Text` value fits in one cell.

## 3. Retrieve the latest diagnostics

```vb
Public Function PDF_GetLastError() As Object
```

Returns a Dictionary containing `ErrorCode`, `ErrorMessage`, and the nine diagnostic keys above. It does not contain `Success` or extracted data. It can return `Nothing` if allocation fails.

It normally describes the most recent accepted API call. A reentrant call rejected as `BUSY` does not overwrite diagnostics belonging to the call already in progress. A successful data call can report success while an earlier output recovery restriction remains. That restriction is held separately and is reported again by the next worksheet API call.

## Display and generated areas

The status bar reports the current processing stage.

- PDF Reader PQ: Reading the PDF
- PDF Reader PQ: Parsing the data
- PDF Reader PQ: Updating the worksheets
- PDF Reader PQ: Finishing and cleaning up

Each generated sheet's managed area extends from A1 to the last row and column recorded in its ownership metadata, including headings. Preservation of custom formatting, comments, formulas, and validation inside this area is not guaranteed. During rollback, a custom formula is restored only as its calculated value at backup time.

Use the data API or copy results to another sheet for custom reports. Normal updates reuse the existing output worksheet objects. No execution button is generated.

## Requirements and limits

- Intended for 32-bit and 64-bit Windows Excel with a working Power Query `Pdf.Tables` connector. No additional references, OCR, custom PDF parser, password removal, or alternative extraction engine are provided.
- Japanese PDFs and paths, local absolute paths, and standard UNC paths accessible to Excel and PQ are supported by the path handling. Relative paths, URLs, and device paths are rejected. Network permissions, credentials, and privacy settings remain requirements of the environment.
- Results depend on PQ extraction. The library does not reproduce the original PDF's appearance, merges, borders, reading order, or physical page count exactly.
- Immediate Esc cancellation during synchronous PQ execution is not guaranteed. Cancellation is accepted at safe boundaries; writing, rollback, and critical cleanup are not abandoned halfway through.

| Limit | Current bound |
|---|---|
| One transferred string or output-cell string | 32,765 UTF-16 code units. Longer strings fail without truncation. |
| Data API internal transfer | 100,000 rows, 256 data columns, and 2,000,000 cells. The cell count also includes four internal metadata columns. |
| Internal transferred text | 16,000,000 UTF-16 code units, including identifiers and names. |
| Each managed output rectangle | Up to 100,000 rows, 120 columns, and 2,000,000 cells, including headings. The text sheet uses four columns. |

The worksheet API also applies output-oriented limits while reading. Page headings and spacing reduce the available body-row count. A smaller grid imposed by the workbook format takes precedence. These bounds are not a capacity guarantee: 32-bit Excel or other open workbooks can exhaust available resources below them.

The library captures necessary Excel settings and restores them at completion, and manages only temporary workbooks it created. It does not change calculation mode. Exact selection, scroll position, or window state is not guaranteed. The APIs do not display MsgBox dialogs or terminate the caller with `End`, `Stop`, or `Application.Quit`.

MIT License · Copyright (c) 2026 Shin
