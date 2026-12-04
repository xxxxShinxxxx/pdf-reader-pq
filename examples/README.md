# Fixed-template invoice example

[`ReadInvoice.bas`](ReadInvoice.bas) is an ASCII-only VBA example, separate from the PDF reader module. It works with either edition and demonstrates the step from a successful text extraction to a validated business record. It accepts a fictional template with these three lines:

```text
Template: INVOICE-DEMO-V1
Invoice Number: INV-00123
Total JPY: 12345
```

Follow the [reader installation instructions](../README.md#installation), then import [`ReadInvoice.bas`](ReadInvoice.bas). The new module is named `modInvoiceExample`.

Save the workbook in a local Windows folder and place [`invoice_valid.pdf`](fixtures/invoice_valid.pdf) beside it. Add another standard module and run:

```vb
Public Sub ReadInvoiceExample()
    Dim invoice As Object
    Dim reason As String
    Dim pdfPath As String

    pdfPath = ThisWorkbook.Path & "\invoice_valid.pdf"
    If modInvoiceExample.TryReadDemoInvoice(pdfPath, invoice, reason) Then
        Debug.Print invoice("InvoiceNumber")  ' String: INV-00123
        Debug.Print invoice("Currency")       ' String: JPY
        Debug.Print invoice("Total")          ' Currency: 12345
    Else
        Debug.Print reason
    End If
End Sub
```

Open the Immediate window with **Ctrl+G** to see the result. In your own macro, supply the absolute local or UNC path for the PDF you want to read.

The result stays `Nothing` on failure, including the rare case where the reader cannot return a Dictionary. The example does not create output sheets or write business records. It calls `PDF_ReadTextFromPath(pdfPath, False)`, so it does not operate the status bar.

The reader can succeed with a nonessential warning (`Severity=1`). This example accepts that successful extraction and still applies all invoice validation rules. Immediately after the call, use `PDF_GetLastError()` if you need the reader's `Warnings` or recovery information; check that the diagnostic object is not `Nothing` before reading it. The `message` argument describes an example failure and remains empty on success.

Production callers should add their actual supplier/template rules, tax and total checks, dates, currencies, and duplicate-document handling before storing results.

## PDF fixtures

All fixtures are synthetic. None represents an actual invoice or payment request.

| File | Expected `TryReadDemoInvoice` result |
|---|---|
| [invoice_valid.pdf](fixtures/invoice_valid.pdf) | True; InvoiceNumber=`INV-00123`, Currency=`JPY`, Total=12345 |
| [invoice_missing_total.pdf](fixtures/invoice_missing_total.pdf) | False; invoice is Nothing |
| [invoice_duplicate_total.pdf](fixtures/invoice_duplicate_total.pdf) | False; invoice is Nothing, even though both amounts match |

Regenerate the files with Python and ReportLab:

```shell
python -m pip install reportlab
python examples/make_invoice_fixtures.py
```

The example requires each label and value to occupy one extracted text line. A PDF whose extraction splits or joins these lines differently is rejected. The example deliberately supports this small template only.

## Minimal parser checks

`TryParseDemoInvoice(text, invoice, reason)` accepts already-extracted text, so validation can be tested independently from Power Query. Build the baseline text with `vbCrLf` between the three lines above; make the changes below one at a time.

| Input change | Expected result |
|---|---|
| No change | True, invoice number retains `00123` |
| Remove `Total JPY:` line | False, Nothing |
| Repeat identical `Total JPY:` line | False, Nothing |
| Replace template with `OTHER-V1` | False, Nothing |
| Replace invoice number with `INV-00A23` | False, Nothing |
| Replace total with `0` | False, Nothing |
| Replace total with `-1` | False, Nothing |
| Replace total with `12.50` | False, Nothing |
| Replace total with `12,345` | False, Nothing |
| Replace total with 13 digits | False, Nothing |
| Call a failing case after a successful case, reusing the same output variable | False; previous invoice is cleared to Nothing |

These are expected outcomes, not a claim that the example has been tested on every Excel installation. Actual executed cases belong in the project's validation record.
