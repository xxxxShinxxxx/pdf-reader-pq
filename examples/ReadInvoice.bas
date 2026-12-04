Attribute VB_Name = "modInvoiceExample"
Option Explicit

' Example only: a fictional, fixed template with three extracted text lines:
' Template: INVOICE-DEMO-V1
' Invoice Number: INV-00123
' Total JPY: 12345
' Each required label must occur exactly once. Amounts are positive integers.
' Import modPdfReaderPQ first. This example does not write business data.

Public Function TryReadDemoInvoice( _
    ByVal pdfPath As String, ByRef invoice As Object, ByRef message As String) As Boolean

    Dim extracted As Object
    Set invoice = Nothing
    message = ""
    On Error GoTo Failed

    Set extracted = modPdfReaderPQ.PDF_ReadTextFromPath(pdfPath, False)
    If extracted Is Nothing Then
        message = "PDF Reader PQ could not return a result."
        Exit Function
    End If
    ' Success remains True for nonessential warnings (Severity 1).
    If Not CBool(extracted("Success")) Then
        message = CStr(extracted("ErrorCode")) & ": " & CStr(extracted("ErrorMessage"))
        Exit Function
    End If
    If Not TryParseDemoInvoice(CStr(extracted("Text")), invoice, message) Then Exit Function
    invoice("PdfPath") = CStr(extracted("PdfPath"))
    TryReadDemoInvoice = True
    Exit Function

Failed:
    message = "Invoice example failed: " & Err.Description
    Set invoice = Nothing
End Function

Public Function TryParseDemoInvoice( _
    ByVal text As String, ByRef invoice As Object, ByRef message As String) As Boolean

    Dim template As String, number As String, amount As String
    Dim i As Long, ch As Long, total As Currency, validated As Object
    Set invoice = Nothing
    message = ""
    On Error GoTo Failed

    If Not ReadUniqueField(text, "Template:", template, message) Then Exit Function
    If template <> "INVOICE-DEMO-V1" Then
        message = "Unsupported invoice template."
        Exit Function
    End If
    If Not ReadUniqueField(text, "Invoice Number:", number, message) Then Exit Function
    If Not ReadUniqueField(text, "Total JPY:", amount, message) Then Exit Function

    If Left$(number, 4) <> "INV-" Or Len(number) < 5 Or Len(number) > 24 Then
        message = "Invoice number must be INV- followed by 1 to 20 digits."
        Exit Function
    End If
    For i = 5 To Len(number)
        ch = AscW(Mid$(number, i, 1))
        If ch < 48 Or ch > 57 Then
            message = "Invoice number contains an unsupported character."
            Exit Function
        End If
    Next i

    If Len(amount) = 0 Or Len(amount) > 12 Then
        message = "Total JPY must contain 1 to 12 digits."
        Exit Function
    End If
    For i = 1 To Len(amount)
        ch = AscW(Mid$(amount, i, 1))
        If ch < 48 Or ch > 57 Then
            message = "Total JPY must be a positive integer without separators."
            Exit Function
        End If
    Next i
    total = CCur(amount)
    If total <= 0 Then
        message = "Total JPY must be greater than zero."
        Exit Function
    End If

    Set validated = CreateObject("Scripting.Dictionary")
    validated("InvoiceNumber") = number
    validated("Currency") = "JPY"
    validated("Total") = total
    Set invoice = validated
    TryParseDemoInvoice = True
    Exit Function

Failed:
    message = "Invoice validation failed: " & Err.Description
    Set invoice = Nothing
End Function

Private Function ReadUniqueField( _
    ByVal text As String, ByVal label As String, _
    ByRef value As String, ByRef message As String) As Boolean

    Dim line As Variant, current As String, matches As Long
    value = ""
    For Each line In Split(Replace(text, vbCr, ""), vbLf)
        current = Trim$(CStr(line))
        If Left$(current, Len(label)) = label Then
            matches = matches + 1
            value = Trim$(Mid$(current, Len(label) + 1))
        End If
    Next line
    If matches <> 1 Or Len(value) = 0 Then
        message = "Required field is missing, empty, or repeated: " & label
        value = ""
        Exit Function
    End If
    ReadUniqueField = True
End Function
