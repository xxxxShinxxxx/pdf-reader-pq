# PDF Reader PQ 1.0.3 migration

When upgrading from 1.00, some layout cells become truly empty rather than zero-length strings. Check COUNTA and similar logic. RawRows retains empty strings. The internal version display remains 1.03.


[日本語](MIGRATION.ja.md) · [API](API.md) · [Errors and recovery](ERRORS.en.md)

Keep a backup of the original workbook and verify the migration on a copy. Use either the Japanese BAS or the English BAS. Both editions use the same module name and public API names.

## Preserved contracts and changes

| Area | Rebuilt implementation |
|---|---|
| Public APIs | Preserves the names, arguments, and types of `PDF_ReadText`, `PDF_ReadTextFromPath`, and `PDF_GetLastError`. |
| Returned data | Preserves the existing nine keys and `TableInfo` structure. See the [API](API.md) for array and value types. |
| Diagnostics | Returns severity, original error details, warnings, recovery scope, and output state. It does not retain every extra key or error code introduced during development. Review callers that depend on key counts or enumeration order. |
| Output target | `ThisWorkbook`, containing the BAS. Normal updates retain existing managed worksheets. |
| Managed area | Starts at A1 and ends at the recorded last row and column. Headings are updated too. |
| Custom changes | Custom formatting, comments, formulas, validation, and similar changes inside the managed area are not preserved by contract. Build custom reports on other sheets or with the data API. |
| Run buttons | Creates no new buttons. Does not automatically delete existing shapes or buttons. |
| Progress | Shows a message only when the stage changes. Animation, elapsed time, and percentages are removed. `showProgress=False` neither reads nor changes the status bar. |
| Dialogs | Keeps the PDF picker when the path is omitted. No API error MsgBox is shown; the caller handles the result. |

## 1. Preserve the workbook and custom content

1. Save the original macro-enabled workbook and make a separate backup. Work on a copy during migration.
2. Export the old BAS for reference if needed. There is no need to delete old development history or recovery evidence.
3. Preserve any custom input, formulas, comments, or formatting from the output sheets on an ordinary separate sheet or another suitable location. Generated content starting at A1 is updated on each read. Output row heights and column widths can also affect cells outside the rectangle in the same rows or columns.
4. If recovery is pending or a backup workbook remains open after a failure, complete the [recovery procedure](ERRORS.en.md#recovery-procedure-for-severity-3) first.

## 2. Handle existing sheet names safely

| Edition | Official text sheet name | Official layout sheet name |
|---|---|---|
| Japanese | `PDF文字` | `PDFレイアウト` |
| English | `PDF Text` | `PDF Layout` |

A matching name does not establish ownership. The library checks the `PQP1` tag, role, and extent in the worksheet property `PdfReaderPQOutput`. Existing output sheets with valid metadata can be reused. When output expands, values or formulas in the added area cause failure without being overwritten.

An untagged old output sheet, a sheet with invalid metadata, or an unrelated sheet with the same name is not overwritten. Migrate it as follows:

1. Secure a workbook backup that includes the existing sheet's contents.
2. Keep the old sheets under different names, such as `Old_PDF Text` and `Old_PDF Layout`, so the official names become available. Choose names that do not conflict with other sheets.
3. Run the new API and let the library create fresh output sheets under the official names.
4. Check formulas and macros that reference the old sheets. The newly generated worksheet is a different Worksheet object from the preserved old one.

**Do not manually add or alter ownership tags to make a sheet appear library-owned.** An incorrect declared extent can make existing data part of the next update. The library also does not remove sheet or workbook protection automatically.

The output sheet names differ between editions. Switching languages does not migrate or delete the other edition's sheets. Preserve their contents and check the selected edition's official sheet names using the same procedure.

## 3. Review old buttons and calling macros

The new implementation does not create, copy, or delete shapes or buttons. An old button can therefore remain after migration.

Manually delete a button in Excel only when you can establish that the old library generated it, and only after backing up the workbook. Do not treat its shape name or assigned macro name alone as proof. Leave shapes of uncertain origin and user-created buttons in place.

To keep using your own button, assign a wrapper macro in your own standard module, for example:

```vb
Public Sub ChooseAndReadPdf()
    Dim diagnostic As Object
    If PDF_ReadText() Then Exit Sub

    Set diagnostic = PDF_GetLastError()
    If diagnostic Is Nothing Then
        Debug.Print "Diagnostic information could not be created."
        Exit Sub
    End If
    Debug.Print diagnostic("Severity"), diagnostic("ErrorCode"), diagnostic("ErrorMessage")
End Sub
```

This is a user-managed button, not a button generated by the library. Cancellation is an ordinary failure result. The caller decides how to notify its user.

## 4. Replace the module and verify the calling workbook

1. In the preserved working copy, replace the old `modPdfReaderPQ` with one BAS in the chosen language. Do not leave another old module with duplicate public API names.
2. Compile in the VBE, including the calling macros. No additional VBA references are required.
3. Read representative PDFs and check text, tables, page information, and worksheet output. Read shorter and longer PDFs consecutively to check existing-sheet updates and removal of obsolete output.
4. Check the required `showText` and `showLayout` combinations. Keep another sheet visible when hiding both outputs.
5. Confirm the caller handles `False`, `Success=False`, and `Nothing`, and examines `Severity`, `RecoveryScope`, and `OutputState`. A call can fail after `PUBLISHED` when critical cleanup fails.

See the [API limits](API.md#requirements-and-limits) for runtime requirements and capacity bounds. Use the [validation record](VALIDATION.md) to distinguish tested Office architectures, language editions, and the environment where the reported failure occurred. This migration procedure does not establish completion of those tests.

MIT License · Copyright (c) 2026 Shin
