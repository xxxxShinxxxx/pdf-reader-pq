Attribute VB_Name = "modInvoiceTests"
Option Explicit

' Separate test module. Neither the PDF reader nor the invoice example is edited.
Public Function Invoice_TestSuite(ByVal fixtureRoot As String) As String
    Dim baseline As String, prefix As String, names As Variant, inputs As Variant
    Dim files As Variant, i As Long, passed As Boolean, good As Boolean
    Dim detail As String, cases As String, count As Long

    good = True
    On Error GoTo Failed
    prefix = "Template: INVOICE-DEMO-V1" & vbCrLf & "Invoice Number: INV-00123"
    baseline = prefix & vbCrLf & "Total JPY: 12345"
    names = Array("parse_valid", "parse_missing_total", "parse_duplicate_total", _
        "parse_wrong_template", "parse_invalid_number", "parse_zero", _
        "parse_negative", "parse_decimal", "parse_separator", "parse_13_digits")
    inputs = Array(baseline, prefix, baseline & vbCrLf & "Total JPY: 12345", _
        Replace(baseline, "INVOICE-DEMO-V1", "OTHER-V1"), _
        Replace(baseline, "INV-00123", "INV-00A23"), _
        prefix & vbCrLf & "Total JPY: 0", prefix & vbCrLf & "Total JPY: -1", _
        prefix & vbCrLf & "Total JPY: 12.50", prefix & vbCrLf & "Total JPY: 12,345", _
        prefix & vbCrLf & "Total JPY: 1234567890123")
    For i = LBound(names) To UBound(names)
        detail = ""
        passed = InvoiceCheckCall(CStr(inputs(i)), False, (i = 0), detail)
        InvoiceAddCase cases, count, CStr(names(i)), passed, detail
        If Not passed Then good = False
    Next i

    detail = ""
    passed = InvoiceCheckReuse(baseline, prefix, detail)
    InvoiceAddCase cases, count, "parse_failure_clears_previous_success", passed, detail
    If Not passed Then good = False

    If Right$(fixtureRoot, 1) <> "\" Then fixtureRoot = fixtureRoot & "\"
    files = Array("invoice_valid.pdf", "invoice_missing_total.pdf", "invoice_duplicate_total.pdf")
    For i = LBound(files) To UBound(files)
        detail = ""
        passed = InvoiceCheckCall(fixtureRoot & CStr(files(i)), True, (i = 0), detail)
        InvoiceAddCase cases, count, "pdf_" & CStr(files(i)), passed, detail
        If Not passed Then good = False
    Next i
    GoTo Finish

Failed:
    good = False
    InvoiceAddCase cases, count, "unexpected_test_error", False, CStr(Err.Number) & ": " & Err.Description
Finish:
    Invoice_TestSuite = "{""success"":" & LCase$(CStr(good)) & ",""count"":" & CStr(count) & ",""cases"": [" & cases & "]}"
End Function

Private Function InvoiceCheckCall(ByVal inputValue As String, ByVal isPdf As Boolean, ByVal expected As Boolean, ByRef detail As String) As Boolean
    Dim invoice As Object, message As String, ok As Boolean
    On Error GoTo Failed
    Set invoice = Nothing
    message = "previous message must be replaced"
    If Not invoice Is Nothing Then detail = "Initial output was not Nothing.": Exit Function
    If isPdf Then
        ok = modInvoiceExample.TryReadDemoInvoice(inputValue, invoice, message)
    Else
        ok = modInvoiceExample.TryParseDemoInvoice(inputValue, invoice, message)
    End If
    If ok <> expected Then detail = "Unexpected Boolean result: " & CStr(ok) & "; " & message: Exit Function
    If expected Then
        If Not InvoiceValidRecord(invoice, message, detail) Then Exit Function
        If isPdf Then
            If Not invoice.Exists("PdfPath") Then detail = "PdfPath missing.": Exit Function
            detail = "requested=" & inputValue & "; returned=" & CStr(invoice("PdfPath"))
            If StrComp(CStr(invoice("PdfPath")), inputValue, vbTextCompare) <> 0 Then detail = detail & "; normalized Windows path differs.": Exit Function
        End If
    Else
        If Not invoice Is Nothing Then detail = "Failure retained an invoice object.": Exit Function
        If Len(message) = 0 Or message = "previous message must be replaced" Then detail = "Failure did not provide a new reason.": Exit Function
    End If
    InvoiceCheckCall = True
    Exit Function
Failed:
    detail = CStr(Err.Number) & ": " & Err.Description
End Function

Private Function InvoiceCheckReuse(ByVal validText As String, ByVal invalidText As String, ByRef detail As String) As Boolean
    Dim invoice As Object, message As String, ok As Boolean
    On Error GoTo Failed
    Set invoice = Nothing
    ok = modInvoiceExample.TryParseDemoInvoice(validText, invoice, message)
    If Not ok Then detail = "Valid setup failed: " & message: Exit Function
    If Not InvoiceValidRecord(invoice, message, detail) Then Exit Function
    ok = modInvoiceExample.TryParseDemoInvoice(invalidText, invoice, message)
    If ok Then detail = "Invalid input returned success.": Exit Function
    If Not invoice Is Nothing Then detail = "Previous successful invoice survived failure.": Exit Function
    If Len(message) = 0 Then detail = "Failure reason is empty.": Exit Function
    InvoiceCheckReuse = True
    Exit Function
Failed:
    detail = CStr(Err.Number) & ": " & Err.Description
End Function

Private Function InvoiceValidRecord(ByVal invoice As Object, ByVal message As String, ByRef detail As String) As Boolean
    If invoice Is Nothing Then detail = "Success returned Nothing.": Exit Function
    If Len(message) <> 0 Then detail = "Success retained an error message.": Exit Function
    If Not invoice.Exists("InvoiceNumber") Or Not invoice.Exists("Currency") Or Not invoice.Exists("Total") Then
        detail = "Required result key missing.": Exit Function
    End If
    If VarType(invoice("InvoiceNumber")) <> vbString Or CStr(invoice("InvoiceNumber")) <> "INV-00123" Then
        detail = "Invoice number or leading zero differs.": Exit Function
    End If
    If VarType(invoice("Currency")) <> vbString Or CStr(invoice("Currency")) <> "JPY" Then
        detail = "Currency differs.": Exit Function
    End If
    If VarType(invoice("Total")) <> vbCurrency Or invoice("Total") <> CCur(12345) Then
        detail = "Amount value or Currency subtype differs.": Exit Function
    End If
    InvoiceValidRecord = True
End Function

Private Sub InvoiceAddCase(ByRef cases As String, ByRef count As Long, ByVal name As String, ByVal passed As Boolean, ByVal detail As String)
    If Len(cases) > 0 Then cases = cases & ","
    cases = cases & "{""name"":" & InvoiceJson(name) & ",""pass"":" & LCase$(CStr(passed)) & ",""detail"":" & InvoiceJson(detail) & "}"
    count = count + 1
End Sub

Private Function InvoiceJson(ByVal value As String) As String
    value = Replace(value, "\", "\\")
    value = Replace(value, Chr$(34), "\" & Chr$(34))
    value = Replace(value, vbCr, "\r")
    value = Replace(value, vbLf, "\n")
    value = Replace(value, vbTab, "\t")
    InvoiceJson = Chr$(34) & value & Chr$(34)
End Function
