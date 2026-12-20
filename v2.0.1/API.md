# PDF Reader 2.0.1 for Excel VBA

Import a single BAS for PQ or JS. Put your calling macro in a separate standard module. To run from Alt+F8 or a button, assign the following macro.

```vb
Public Sub ImportReport()
    Call PDF_Import()
End Sub
```

The picker opens only when the path is omitted. Cancelling leaves the destination unchanged. The default destination is the workbook active at the start of the call.

## Public functions

| Call | Behaviour |
|---|---|
| `PDF_Read(pdfPath)` | Returns a Dictionary. Requires an absolute local or UNC path, or a single cell containing it. Opens no picker and creates no result sheet. |
| `PDF_Import([pdfPath], [outputMode], [outputWorkbook], [sheetName], [numberIfExists], [showSheet])` | Returns data and writes one report. All arguments can be omitted. An explicit empty string produces EMPTY_PATH. |
| `PDF_PickFile()` | Returns the chosen path or an empty string. A cancelled picker records CANCELLED. |
| `PDF_GetLastError()` | Returns a separate diagnostic Dictionary. |
| `PDF_Version()` | Returns the product version string. |
| `PDF_ResetRecovery([force])` | Checks recovery restrictions on the active workbook. Defaults to False for force. |

```vb
Public Sub ImportDetails()
    Dim r As Object
    Set r = PDF_Import(outputMode:=PDF_OUTPUT_CELLS, _
                       outputWorkbook:=ThisWorkbook, _
                       sheetName:="Details", numberIfExists:=True)
    If r Is Nothing Then Exit Sub
    If r("ReadSucceeded") Then Debug.Print r("PageCount"), r("Text")
    If r("WriteSucceeded") Then Debug.Print r("WorkbookName"), r("SheetName")
    If Not r("Success") Then Debug.Print r("ErrorCode"), r("ErrorMessage")
End Sub
```

## Destination

`PDF_OUTPUT_LAYOUT` (1, PDF Layout) is the default. `PDF_OUTPUT_ROWS` (2, PDF Rows) lists lines. `PDF_OUTPUT_CELLS` (3, PDF Cells) writes one row per nonblank cell. Set DEFAULT_OUTPUT_MODE to change the default.

Use an open Workbook or its name, and a sheet name or Worksheet from that book. With numberIfExists set to True the first free suffix such as (1) is used. The default False allows updates only to matching Reader-managed sheets. Keep user edits outside the managed range. showSheet defaults to True. Hiding a sheet requires another visible sheet. Both operations show text progress, restore prior text and visibility, and clear the exact stale message FALSE.

## Result and recovery

Both operations return the same keys on normal success, cancellation and failure. Check Success for overall completion. ReadSucceeded means extracted data is available, even after a later output failure. WriteSucceeded means publication was verified. It is False for a read-only call. If cleanup fails after publication, both flags can be True with Success False. Check OutputState before retrying.

- Data fields include PdfPath, PageCount, Text, RawRows (page number in the first column), Tables and TableInfo. Regions and LicenseText hold JS details and are empty in PQ.
- WorkbookName, SheetName and OutputMode describe the target when available. OutputState is UNTOUCHED, PUBLISHED, ROLLED_BACK or ROLLBACK_FAILED.
- Diagnostics include ErrorCode, ErrorMessage, ErrorStage, Severity, NativeErrorNumber, NativeErrorSource, NativeErrorDescription, Warnings, RecoveryRequired, RecoveryScope, OutputState and LastCallBusy. A reentrant call returns BUSY and LastCallBusy=True. The outer call retains its own diagnostics.

On rollback failure, avoid saving over the original. Verify the backup and repair the affected workbook manually. Activate that workbook before calling PDF_ResetRecovery(True) to acknowledge the repair. Other books remain protected. For MODULE_SESSION, check Excel settings and remaining temporary books and reopen the macro workbook after recovery.

## Migrating

Replace PDF_ReadTextFromPath with PDF_Read and PDF_ReadAndWrite with PDF_Import. To replace the old Boolean PDF_ReadText call, assign the PDF_Import result with Set and check its Success key. To keep the previous default destination, pass outputWorkbook:=ThisWorkbook explicitly.
