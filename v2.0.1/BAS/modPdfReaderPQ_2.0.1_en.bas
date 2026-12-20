Attribute VB_Name = "modPdfReaderPQ"
Option Explicit

' SPDX-License-Identifier: MIT
' MIT License
'
' Copyright (c) 2026 Shin
'
' Permission is hereby granted, free of charge, to any person obtaining a copy
' of this software and associated documentation files (the "Software"), to deal
' in the Software without restriction, including without limitation the rights
' to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
' copies of the Software, and to permit persons to whom the Software is
' furnished to do so, subject to the following conditions:
'
' The above copyright notice and this permission notice shall be included in all
' copies or substantial portions of the Software.
'
' THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
' IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
' FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
' AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
' LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
' OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
' SOFTWARE.

' Single-sheet output. Select a mode or configure the default below.
' Generated output ranges are dedicated to this library. Custom formatting,
' comments and formulas inside those ranges are not preserved.
' Synchronous Power Query does not guarantee immediate Esc cancellation.

Private Const MODULE_NAME As String = "modPdfReaderPQ"
Private Const MODULE_VERSION As String = "2.0.1"
Private Const PQ_DEBUG_TIMING As Boolean = False
Public Enum PDF_OutputMode
    PDF_OUTPUT_LAYOUT = 1
    PDF_OUTPUT_ROWS = 2
    PDF_OUTPUT_CELLS = 3
End Enum

' User settings. Both reading functions report their status.
Private Const DEFAULT_OUTPUT_MODE As Long = PDF_OUTPUT_LAYOUT
Private Const SHEET_NAME_LAYOUT As String = "PDF Layout"
Private Const SHEET_NAME_ROWS As String = "PDF Rows"
Private Const SHEET_NAME_CELLS As String = "PDF Cells"
Private Const DEFAULT_NUMBER_IF_EXISTS As Boolean = False
Private Const DEFAULT_SHOW_SHEET As Boolean = True
Private Const COLUMN_JOIN_DELIMITER As String = " "

Private Const MAX_SHEET_NAME As Long = 31
Private Type OUTPUT_DESTINATION
    Book As Workbook
    SheetName As String
    Role As String
    Mode As PDF_OutputMode
    Numbered As Boolean
    ShowSheet As Boolean
End Type
' A request has exactly one operation. This enum is private to the reader.
Private Enum ReaderOperation
    READ_DATA = 1
    READ_AND_WRITE = 2
End Enum

' Lifetime: one accepted read. No Excel objects and no process-wide document cache.
' RawRows is page-first. Lines holds private row spans in PQ or four-column source rows in JS.
' Regions preserve source cell coordinates, spans and borders when available.
Private Type ReaderDocument
    PdfPath As String
    PageCount As Long
    Text As String
    RawRows As Variant
    Tables As Collection
    TableInfo As Collection
    Lines As Variant
    Regions As Collection
    LicenseText As String
End Type

' Values include the eight heading rows. The source is never used as a write buffer.
Private Type ReaderReport
    Mode As PDF_OutputMode
    Data As Variant
    LastRow As Long
    Cols As Long
    Widths As Variant
    MergedRows As Object
    PageHeaders As Collection
    BodyRanges As Collection
    Sections As Collection
End Type
Private Const TEMP_QUERY_NAME As String = "__TempPdfQueryReader__"
Private Const PQ_CELL_PREFIX As String = "|"
Private Const EXCEL_MAX_CELL_CHARS As Long = 32765
Private Const MAX_PQ_ROWS As Long = 100000
Private Const MAX_PQ_COLUMNS As Long = 256
Private Const MAX_PQ_CELLS As Long = 2000000
Private Const MAX_PQ_TEXT_CHARS As Long = 16000000
Private Type PQItem
    Id As String
    ItemName As String
    Width As Long
    PageNo As Long
    TableRows As Collection
    HasText As Boolean
End Type

Private Type PQIndex
    Items() As PQItem
    ItemCount As Long
    PageCount As Long
    PageWidth As Long
    PageRowCount As Long
    PageItem() As Long
    HasPageText As Boolean
End Type

Private Const READER_ERROR As Long = vbObjectError + 7100

Private Type APP_SESSION_STATE
    hasCalc As Boolean
    prevCalc As Long
    hasEvents As Boolean
    prevEvents As Boolean
    hasAlerts As Boolean
    prevAlerts As Boolean
    hasCancel As Boolean
    prevCancel As Long
    hasScreen As Boolean
    prevScreen As Boolean
    hasStatus As Boolean
    prevStatus As Variant
    hasDisplayStatus As Boolean
    prevDisplayStatus As Boolean
    prevWorkbook As Workbook
    prevSheet As Object
End Type

Private mBusy As Boolean
Private mLastCallBusy As Boolean
Private mSessionActive As Boolean
Private mLastCancelCheckMs As Double
Private mCritical As Boolean
Private mInFinish As Boolean
Private mStatusWritable As Boolean
Private mStatusStage As String
Private mCurrentStage As String
Private mCommitState As String
Private mLastErrorCode As String
Private mLastErrorMessage As String
Private mSeverity As Long
Private mErrorStage As String
Private mNativeNumber As Long
Private mNativeSource As String
Private mNativeDescription As String
Private mWarnings As String
Private mRecoveryScope As String
Private mRecoveryGlobal As String
Private mRecoveryOutput As String
Private mBlockedBooks As Collection
Private mReadBook As Workbook
Private mReadCloseAttempted As Boolean

' Persisted sheet property and tag are shared with previous workbooks.
Private Const READER_OUTPUT_PROPERTY As String = "PdfReaderPQOutput"
Private Const READER_OUTPUT_TAG As String = "PQP1"
Private Const READER_OUTPUT_FIRST_ROW As Long = 9
Private Const READER_OUTPUT_MAX_ROWS As Long = 100000
Private Const READER_OUTPUT_MAX_COLS As Long = 120
Private Const READER_OUTPUT_MAX_CELLS As Double = 2000000#

Private Const MAX_SNAPSHOT_CHARS As Long = 32766
' Both entry points return the same keys, including on validation failures.
Public Function PDF_Read(ByVal pdfPath As Variant) As Object
    Set PDF_Read = ReaderRun(READ_DATA, pdfPath)
End Function

Public Function PDF_Import( _
    Optional ByVal pdfPath As Variant, _
    Optional ByVal outputMode As PDF_OutputMode = DEFAULT_OUTPUT_MODE, _
    Optional ByVal outputWorkbook As Variant, _
    Optional ByVal sheetName As Variant, _
    Optional ByVal numberIfExists As Boolean = DEFAULT_NUMBER_IF_EXISTS, _
    Optional ByVal showSheet As Boolean = DEFAULT_SHOW_SHEET) As Object
    Set PDF_Import = ReaderRun(READ_AND_WRITE, pdfPath, outputMode, _
        outputWorkbook, sheetName, numberIfExists, showSheet)
End Function

Public Function PDF_PickFile() As String
    PDF_PickFile = ""
    If Not ReaderEnter() Then Exit Function
    On Error GoTo Failed
    If ReaderAllowed() Then PDF_PickFile = ReaderChoosePdf()
Finish:
    ReaderLeave
    Exit Function
Failed:
    ReaderRecordFailure "DIALOG_ERROR", Err.Description, "SELECT_FILE", Err.Number, Err.Source, Err.Description
    Resume Finish
End Function

Public Function PDF_GetLastError() As Object
    Dim result As Object
    Set result = CreateObject("Scripting.Dictionary")
    ReaderCopyDiagnostics result, mLastCallBusy
    Set PDF_GetLastError = result
End Function

Public Function PDF_Version() As String
    PDF_Version = MODULE_VERSION
End Function

' Acknowledges manual recovery of the active output book only.
Public Function PDF_ResetRecovery(Optional ByVal force As Boolean = False) As Boolean
    Dim wb As Workbook
    If Not ReaderEnter() Then Exit Function
    On Error GoTo Failed
    If Not ReaderAllowed() Then GoTo Finish
    Set wb = Application.ActiveWorkbook
    If wb Is Nothing Then
        ReaderRecordFailure "INVALID_WORKBOOK", "Use a workbook open in this Excel instance.", "ENTRY", 0, "", ""
    Else
        PDF_ResetRecovery = Not ReaderBlocked(wb, force)
    End If
Finish:
    ReaderLeave
    Exit Function
Failed:
    ReaderRecordFailure "RECOVERY_REQUIRED", Err.Description, "ENTRY", Err.Number, Err.Source, Err.Description, 3, "WORKBOOK"
    Resume Finish
End Function

Private Function ReaderBook(ByVal arg As Variant) As Workbook
    Dim wb As Workbook
    For Each wb In Application.Workbooks
        If IsObject(arg) Then
            If wb Is arg Then Set ReaderBook = wb: Exit Function
        ElseIf VarType(arg) = vbString Then
            If StrComp(wb.Name, CStr(arg), vbTextCompare) = 0 Then Set ReaderBook = wb: Exit Function
        End If
    Next
    RaiseReaderError "INVALID_WORKBOOK", "Use a workbook open in this Excel instance."
End Function

Private Function ReaderSheetName(ByVal arg As Variant, ByVal wb As Workbook) As String
    Dim value As String, i As Long, ch As String
    If IsObject(arg) Then
        If TypeName(arg) <> "Worksheet" Then GoTo Invalid
        If Not arg.Parent Is wb Then GoTo Invalid
        value = arg.Name
    ElseIf VarType(arg) = vbString Then
        value = CStr(arg)
    Else
        GoTo Invalid
    End If
    If Len(Trim$(value)) = 0 Or Len(value) > MAX_SHEET_NAME Then GoTo Invalid
    If Left$(value, 1) = "'" Or Right$(value, 1) = "'" Then GoTo Invalid
    For i = 1 To Len(value)
        ch = Mid$(value, i, 1)
        If (AscW(ch) And &HFFFF&) < 32 Or InStr(1, ":\/?*[]", ch, vbBinaryCompare) > 0 Then GoTo Invalid
    Next
    Select Case UCase$(value)
        Case "HISTORY", "_PDFSTAGE", "_PDFLAYOUTSTAGE", "_PDFRAWBACKUP", "_PDFLAYOUTBACKUP", "_PDFLAYOUTMETA", "_PDFLICENSE"
            GoTo Invalid
    End Select
    ReaderSheetName = value
    Exit Function
Invalid:
    RaiseReaderError "INVALID_SHEET_NAME", "The output sheet name is invalid or reserved."
End Function

Private Function ReaderNameTaken(ByVal wb As Workbook, ByVal value As String) As Boolean
    Dim sh As Object
    For Each sh In wb.Sheets
        If StrComp(sh.Name, value, vbTextCompare) = 0 Then ReaderNameTaken = True: Exit Function
    Next
End Function

Private Function ReaderFreeName(ByVal wb As Workbook, ByVal baseName As String) As String
    Dim n As Long, suffix As String, candidate As String, stem As String, unit As Long
    candidate = baseName
    Do While ReaderNameTaken(wb, candidate)
        n = n + 1
        suffix = "(" & CStr(n) & ")"
        stem = Left$(baseName, MAX_SHEET_NAME - Len(suffix))
        unit = AscW(Right$(stem, 1)) And &HFFFF&
        If unit >= &HD800& And unit <= &HDBFF& Then stem = Left$(stem, Len(stem) - 1)
        candidate = stem & suffix
    Loop
    ReaderFreeName = candidate
End Function

Private Sub ReaderResolveTarget(ByRef dest As OUTPUT_DESTINATION, ByVal mode As PDF_OutputMode, _
        ByVal bookArg As Variant, ByVal numbered As Boolean, ByVal visible As Boolean, Optional ByVal sheetArg As Variant)
    Dim defaultName As String
    Select Case mode
        Case PDF_OUTPUT_LAYOUT: defaultName = SHEET_NAME_LAYOUT: dest.Role = "LAYOUT"
        Case PDF_OUTPUT_ROWS: defaultName = SHEET_NAME_ROWS: dest.Role = "ROWS"
        Case PDF_OUTPUT_CELLS: defaultName = SHEET_NAME_CELLS: dest.Role = "CELLS"
        Case Else: RaiseReaderError "INVALID_OPTION", "The output mode is invalid."
    End Select
    Set dest.Book = ReaderBook(bookArg)
    dest.Mode = mode: dest.Numbered = numbered: dest.ShowSheet = visible
    If IsMissing(sheetArg) Then sheetArg = defaultName
    dest.SheetName = ReaderSheetName(sheetArg, dest.Book)
    If numbered Then dest.SheetName = ReaderFreeName(dest.Book, dest.SheetName)
End Sub

Private Sub ReaderCheckTarget(ByRef dest As OUTPUT_DESTINATION)
    Dim code As String, message As String
    If Not ReaderValidateTarget(dest, code, message) Then RaiseReaderError code, message
End Sub
' A rejected call must never clear the owner's errors, warnings or recovery flags.
Private Function ReaderEnter() As Boolean
    mLastCallBusy = mBusy
    If mBusy Then Exit Function
    mBusy = True
    ClearLastError
    mRecoveryOutput = ""
    mCommitState = "UNTOUCHED": mCurrentStage = "VALIDATE"
    ReaderEnter = True
End Function

Private Sub ReaderLeave()
    mLastCallBusy = False
    mBusy = False
End Sub

Private Function ReaderAllowed() As Boolean
    If IsWorksheetFormulaCall() Then
        ReaderRecordFailure "INVALID_CALL", "Call this library from a VBA macro, not from a worksheet formula.", "ENTRY", 0, "", ""
    ElseIf Len(mRecoveryGlobal) > 0 Then
        ReaderRecordFailure "RECOVERY_REQUIRED", mRecoveryGlobal, "ENTRY", 0, "", "", 3, "MODULE_SESSION"
    Else
        ReaderAllowed = True
    End If
End Function

Private Function ReaderRun( _
    ByVal operation As ReaderOperation, Optional ByVal pathArgument As Variant, _
    Optional ByVal mode As PDF_OutputMode = DEFAULT_OUTPUT_MODE, _
    Optional ByVal bookArg As Variant, Optional ByVal sheetArg As Variant, _
    Optional ByVal numberArg As Boolean, Optional ByVal visible As Boolean) As Object

    Dim dest As OUTPUT_DESTINATION, state As APP_SESSION_STATE, result As Object
    Dim cleanPath As String, code As String, message As String
    Dim finishing As Boolean
    Dim number As Long, source As String, description As String
    Set result = CreateEmptyResult()
    If Not ReaderEnter() Then
        ReaderCopyDiagnostics result, True
        Set ReaderRun = result
        Exit Function
    End If
    On Error GoTo Failed
    If Not ReaderAllowed() Then GoTo Finish
    If operation = READ_AND_WRITE Then
        ' Bind once, before a dialog, DoEvents or a temporary workbook can change focus.
        If IsMissing(bookArg) Then Set bookArg = Application.ActiveWorkbook
        ReaderResolveTarget dest, mode, bookArg, numberArg, visible, sheetArg
        If ReaderBlocked(dest.Book) Then GoTo Finish
        ReaderCheckTarget dest
    End If

    If operation = READ_AND_WRITE And IsMissing(pathArgument) Then
        cleanPath = ReaderChoosePdf()
        If Len(cleanPath) = 0 Then GoTo Finish
    ElseIf Not ResolvePathArgument(pathArgument, cleanPath) Then
        RaiseReaderError "EMPTY_PATH", "Specify a nonempty PDF file path."
    End If
    mCurrentStage = "VALIDATE_PATH"
    If Not ValidatePdfFilePath(cleanPath, code, message) Then
        ReaderRecordFailure code, message, mCurrentStage, 0, "", ""
        GoTo Finish
    End If
    BeginAppSession state
    ReaderSetStage "READ_PDF"
    ReaderExecute state, cleanPath, operation, dest, result
Finish:
    finishing = True: mInFinish = True
    EndAppSession state
ReturnResult:
    If Len(mRecoveryOutput) > 0 And operation = READ_AND_WRITE Then
        On Error GoTo CannotBlock
        ReaderRememberBlocked dest.Book
        On Error GoTo Failed
    End If
    Set ReaderRun = ReaderFinalizeResult(result, operation, cleanPath)
    mInFinish = False
    ReaderLeave
    Exit Function
Failed:
    number = Err.Number: source = Err.Source: description = Err.Description
    ResolveRuntimeError number, description, source, ReaderFailureCode(number, mCurrentStage), code, message
    If finishing Then
        ReaderRecordFailure code, message, "CLEANUP", number, source, description, 3, "MODULE_SESSION"
        Resume ReturnResult
    End If
    ReaderRecordError code, message, number, source, description
    Resume Finish
CannotBlock:
    mRecoveryGlobal = mRecoveryOutput
    mRecoveryOutput = ""
    Resume ReturnResult
End Function

Private Function ReaderBlocked(ByVal wb As Workbook, Optional ByVal acknowledge As Boolean = False) As Boolean
    Dim item As Object, i As Long
    If mBlockedBooks Is Nothing Then Exit Function
    For i = mBlockedBooks.Count To 1 Step -1
        Set item = mBlockedBooks(i)
        If item("Book") Is wb Then
            If acknowledge Then
                mBlockedBooks.Remove i
            Else
                ReaderRecordFailure "OUTPUT_RECOVERY_REQUIRED", CStr(item("Message")), "ENTRY", 0, "", "", 3, "WORKBOOK"
                ReaderBlocked = True
            End If
            Exit Function
        End If
    Next
End Function

Private Sub ReaderRememberBlocked(ByVal wb As Workbook)
    Dim item As Object
    If wb Is Nothing Then Exit Sub
    If mBlockedBooks Is Nothing Then Set mBlockedBooks = New Collection
    For Each item In mBlockedBooks
        If item("Book") Is wb Then Exit Sub
    Next
    Set item = CreateObject("Scripting.Dictionary")
    Set item("Book") = wb
    item("Message") = mRecoveryOutput
    mBlockedBooks.Add item
End Sub
Private Sub EngineExtract(ByRef doc As ReaderDocument)
    mReadCloseAttempted = False
    ReadPdfCore doc.PdfPath, MAX_PQ_ROWS, MAX_PQ_COLUMNS, CDbl(MAX_PQ_CELLS), doc
    If mSeverity < 2 And doc.Tables Is Nothing Then RaiseReaderError "INVALID_RESULT", "Could not retrieve the extraction result."
End Sub

Private Sub EnginePublish(ByRef state As APP_SESSION_STATE, ByRef dest As OUTPUT_DESTINATION, _
        ByRef plan As ReaderReport, ByVal snap As Object, ByVal licenseText As String)
    PQBeginCalculation state
    ReaderCommitReport dest, plan, snap, Nothing, Nothing
End Sub

Private Function ReaderFailureCode(ByVal number As Long, ByVal stage As String) As String
    ReaderFailureCode = "UNEXPECTED_ERROR"
End Function

Private Sub ReaderRecordError(ByVal code As String, ByVal message As String, ByVal number As Long, _
        ByVal source As String, ByVal description As String)
    ReaderRecordFailure code, message, mCurrentStage, number, source, description
End Sub
Private Sub BeginAppSession(ByRef state As APP_SESSION_STATE)
    Dim value As Variant
    mCurrentStage = "SETUP"
    state.prevCancel = Application.EnableCancelKey
    state.hasCancel = True: mSessionActive = True
    mCritical = False: mInFinish = False: mStatusStage = "": mStatusWritable = False
    Application.EnableCancelKey = xlErrorHandler
    state.prevEvents = Application.EnableEvents
    If state.prevEvents Then
        state.hasEvents = True
        Application.EnableEvents = False
    End If
    ReaderBeginExtras state
    If ReaderCaptureOptional("StatusBar", value) Then
        state.prevStatus = value: state.hasStatus = True: mStatusWritable = True
    End If
    If ReaderCaptureOptional("DisplayStatusBar", value) Then
        state.prevDisplayStatus = CBool(value)
        If Not state.prevDisplayStatus Then
            state.hasDisplayStatus = True
            ReaderSetOptional "DisplayStatusBar", True
        End If
    End If
End Sub
Private Sub ReaderBeginExtras(ByRef state As APP_SESSION_STATE)
    Dim value As Variant
    mLastCancelCheckMs = NowMs()
    state.prevAlerts = Application.DisplayAlerts
    If state.prevAlerts Then
        state.hasAlerts = True
        Application.DisplayAlerts = False
    End If
    If ReaderCaptureOptional("ScreenUpdating", value) Then
        state.prevScreen = CBool(value)
        If state.prevScreen Then
            state.hasScreen = True
            ReaderSetOptional "ScreenUpdating", False
        End If
    End If
    PQCaptureView state
End Sub

Private Sub PQBeginCalculation(ByRef state As APP_SESSION_STATE)
    Dim value As Variant, previous As Long, attempted As Boolean
    Dim number As Long, source As String, description As String
    On Error GoTo Failed
    If Not ReaderCaptureOptional("Calculation", value) Then Exit Sub
    previous = CLng(value)
    If previous = xlCalculationManual Then Exit Sub
    attempted = True
    ReaderSetOptional "Calculation", xlCalculationManual
    If ReaderCaptureOptional("Calculation", value) Then
        If CLng(value) = xlCalculationManual Then
            state.prevCalc = previous
            state.hasCalc = True
            Exit Sub
        End If
        If CLng(value) = previous Then Exit Sub
    End If
    ' If Excel cannot confirm the new setting, restore the original immediately.
    ReaderRestoreCritical "Calculation", previous
    Exit Sub
Failed:
    number = Err.Number: source = Err.Source: description = Err.Description
    If attempted And Not state.hasCalc Then ReaderRestoreCritical "Calculation", previous
    Err.Raise number, source, description
End Sub

Private Sub EndAppSession(ByRef state As APP_SESSION_STATE)
    If Not mSessionActive And Not state.hasCancel Then Exit Sub
    ReaderSetStage "CLEANUP"
    ReaderDisableCancellationForCleanup
    If Not mReadCloseAttempted Then
        mReadCloseAttempted = True
        ReaderCloseOwnedWorkbook mReadBook, "PDF reading"
    End If
    PQRestoreView state
    If state.hasCalc Then ReaderRestoreCritical "Calculation", state.prevCalc
    If state.hasEvents Then ReaderRestoreCritical "EnableEvents", state.prevEvents
    If state.hasAlerts Then ReaderRestoreCritical "DisplayAlerts", state.prevAlerts
    If state.hasScreen Then ReaderSetOptional "ScreenUpdating", state.prevScreen
    ReaderRestoreStatusBar state
    If state.hasCancel Then ReaderRestoreCritical "EnableCancelKey", state.prevCancel
    mSessionActive = False: mStatusWritable = False: mStatusStage = "": mCritical = False
End Sub

Private Sub ReaderSetStage(ByVal stage As String)
    Dim message As String, number As Long, source As String, description As String
    mCurrentStage = stage
    If Not mSessionActive Or Not mStatusWritable Then Exit Sub
    If stage = mStatusStage Then Exit Sub
    Select Case stage
        Case "READ_PDF": message = "PDF Reader PQ: Reading the PDF"
        Case "PARSE_DATA": message = "PDF Reader PQ: Parsing the data"
        Case "WRITE_OUTPUT": message = "PDF Reader PQ: Updating the worksheets"
        Case "CLEANUP": message = "PDF Reader PQ: Finishing and cleaning up"
        Case Else: Exit Sub
    End Select
    mStatusStage = stage
    On Error GoTo Unavailable
    Application.StatusBar = message
    Exit Sub
Unavailable:
    number = Err.Number: source = Err.Source: description = Err.Description
    mStatusWritable = False
    If number = 18 And Not mCritical And Not mInFinish Then Err.Raise number, source, description
    ReaderWarn "StatusBar: " & CStr(number) & " " & description
End Sub

Private Sub ReaderRestoreStatusBar(ByRef state As APP_SESSION_STATE)
    Dim message As String
    If state.hasStatus Then
        ' On Excel 2024 a Boolean reset can read back as the text "FALSE".
        ' An empty string restores Excel control without replaying that text on the next run.
        If VarType(state.prevStatus) = vbString Then message = state.prevStatus
        If StrComp(message, "FALSE", vbBinaryCompare) = 0 Then message = vbNullString
        ReaderSetOptional "StatusBar", message
    End If
    If state.hasDisplayStatus Then ReaderSetOptional "DisplayStatusBar", state.prevDisplayStatus
End Sub

Private Sub ReaderBeginCritical()
    mCritical = True
    Application.EnableCancelKey = xlDisabled
End Sub

Private Sub ReaderDisableCancellationForCleanup()
    Dim number As Long, source As String, description As String
    On Error Resume Next
    Err.Clear
    ReaderBeginCritical
    number = Err.Number: source = Err.Source: description = Err.Description
    Err.Clear
    On Error GoTo 0
    If number <> 0 Then
        ReaderRecordFailure "CLEANUP_FAILED", "Cancellation could not be controlled during cleanup.", _
            "CLEANUP", number, source, description, 3, "MODULE_SESSION"
    End If
End Sub

Private Function ReaderCaptureOptional(ByVal name As String, ByRef value As Variant) As Boolean
    Dim number As Long, source As String, description As String
    On Error GoTo Unavailable
    value = CallByName(Application, name, VbGet)
    ReaderCaptureOptional = True
    Exit Function
Unavailable:
    number = Err.Number: source = Err.Source: description = Err.Description
    If number = 18 And Not mCritical And Not mInFinish Then Err.Raise number, source, description
    ReaderWarn name & ": " & CStr(number) & " " & description
End Function

Private Sub ReaderSetOptional(ByVal name As String, ByVal value As Variant)
    Dim number As Long, source As String, description As String
    On Error GoTo Unavailable
    CallByName Application, name, VbLet, value
    Exit Sub
Unavailable:
    number = Err.Number: source = Err.Source: description = Err.Description
    If number = 18 And Not mCritical And Not mInFinish Then Err.Raise number, source, description
    ReaderWarn name & ": " & CStr(number) & " " & description
End Sub

Private Function WorkbookIsOpen(ByVal target As Workbook) As Boolean
    Dim wb As Workbook
    If target Is Nothing Then Exit Function
    For Each wb In Application.Workbooks
        If wb Is target Then WorkbookIsOpen = True: Exit Function
    Next wb
End Function

Private Sub ReaderEndCritical()
    If mSessionActive And Not mInFinish Then ReaderRestoreCritical "EnableCancelKey", xlErrorHandler
    mCritical = False
End Sub

Private Sub ReaderRestoreCritical(ByVal name As String, ByVal value As Variant)
    Dim actual As Variant, number As Long, source As String, description As String
    On Error GoTo Failed
    CallByName Application, name, VbLet, value
    actual = CallByName(Application, name, VbGet)
    If actual <> value Then RaiseReaderError "CLEANUP_FAILED", name & " did not match its saved value."
    Exit Sub
Failed:
    number = Err.Number: source = Err.Source: description = Err.Description
    ReaderRecordFailure "CLEANUP_FAILED", name & " could not be restored. " & description, _
        "RESTORE_" & UCase$(name), number, source, description, 3, "MODULE_SESSION"
End Sub

Private Function ReaderCloseOwnedWorkbook(ByRef wb As Workbook, ByVal purpose As String) As Boolean
    Dim name As String, number As Long, source As String, description As String
    On Error GoTo Failed
    If wb Is Nothing Then ReaderCloseOwnedWorkbook = True: Exit Function
    name = wb.Name
    If wb Is ThisWorkbook Then RaiseReaderError "CLEANUP_FAILED", "The output workbook cannot be closed as a temporary workbook."
    If WorkbookIsOpen(wb) Then wb.Close SaveChanges:=False
    If WorkbookIsOpen(wb) Then RaiseReaderError "CLEANUP_FAILED", "The temporary workbook could not be closed."
    Set wb = Nothing
    ReaderCloseOwnedWorkbook = True
    Exit Function
Failed:
    number = Err.Number: source = Err.Source: description = Err.Description
    ReaderRecordFailure "CLEANUP_FAILED", purpose & " / " & name & ": " & description, _
        "CLOSE_TEMP", number, source, description, 3, "MODULE_SESSION"
End Function
Private Sub ReaderCheckCancel()
    Dim currentMs As Double
    If Not mSessionActive Or mCritical Or mInFinish Then Exit Sub
    currentMs = NowMs()
    If ElapsedMs(mLastCancelCheckMs, currentMs) >= 100# Then
        mLastCancelCheckMs = currentMs
        DoEvents
    End If
End Sub

Private Sub PQCaptureView(ByRef state As APP_SESSION_STATE)
    Dim number As Long, source As String, description As String
    On Error GoTo Unavailable
    Set state.prevWorkbook = Application.ActiveWorkbook
    Set state.prevSheet = Application.ActiveSheet
    Exit Sub
Unavailable:
    number = Err.Number: source = Err.Source: description = Err.Description
    If number = 18 Then Err.Raise number, source, description
    ReaderWarn "View: " & CStr(number) & " " & description
End Sub

Private Sub PQRestoreView(ByRef state As APP_SESSION_STATE)
    On Error GoTo Unavailable
    If WorkbookIsOpen(state.prevWorkbook) Then
        state.prevWorkbook.Activate
        If Not state.prevSheet Is Nothing Then
            If state.prevSheet.Visible = xlSheetVisible Then state.prevSheet.Activate
        End If
    End If
    Exit Sub
Unavailable:
    ReaderWarn "View: " & CStr(Err.Number) & " " & Err.Description
End Sub
Private Sub ClearLastError()
    mLastErrorCode = "": mLastErrorMessage = "": mSeverity = 0
    mErrorStage = "": mNativeNumber = 0: mNativeSource = "": mNativeDescription = ""
    mWarnings = "": mRecoveryScope = ""
End Sub

Private Sub ReaderRecordFailure( _
    ByVal code As String, ByVal message As String, ByVal stage As String, _
    ByVal nativeNumber As Long, ByVal nativeSource As String, ByVal nativeDescription As String, _
    Optional ByVal severity As Long = 2, Optional ByVal scope As String = "")

    If Len(mLastErrorCode) = 0 Then
        mLastErrorCode = code: mLastErrorMessage = message: mErrorStage = stage
        mNativeNumber = nativeNumber: mNativeSource = nativeSource: mNativeDescription = nativeDescription
    ElseIf InStr(1, mLastErrorMessage, message, vbBinaryCompare) = 0 Then
        AppendDetail mLastErrorMessage, "[" & code & "] " & message
    End If
    If severity > mSeverity Then mSeverity = severity
    If scope = "MODULE_SESSION" Then
        mRecoveryScope = scope
        If Len(mRecoveryGlobal) = 0 Then
            mRecoveryGlobal = message & vbCrLf & "Check the Excel settings and remaining temporary workbooks. After recovery, reopen this workbook."
        ElseIf InStr(1, mRecoveryGlobal, message, vbBinaryCompare) = 0 Then
            AppendDetail mRecoveryGlobal, "[" & stage & "] " & message
        End If
        If InStr(mLastErrorMessage, "Check the Excel settings and remaining temporary workbooks. After recovery, reopen this workbook.") = 0 Then
            AppendDetail mLastErrorMessage, "Check the Excel settings and remaining temporary workbooks. After recovery, reopen this workbook."
        End If
    ElseIf scope = "WORKBOOK" Then
        If mRecoveryScope <> "MODULE_SESSION" Then mRecoveryScope = scope
        If Len(mRecoveryOutput) = 0 Then mRecoveryOutput = message
    End If
End Sub

Private Sub ReaderWarn(ByVal message As String)
    AppendDetail mWarnings, message
    If mSeverity = 0 Then mSeverity = 1
End Sub

Private Sub ReaderCopyDiagnostics(ByVal result As Object, Optional ByVal rejectedBusy As Boolean = False)
    result("LastCallBusy") = rejectedBusy
    If rejectedBusy Then
        result("ErrorCode") = "BUSY": result("ErrorMessage") = "Another PDF is being read."
        result("Severity") = 2&: result("ErrorStage") = "ENTRY"
        result("NativeErrorNumber") = 0&: result("NativeErrorSource") = "": result("NativeErrorDescription") = ""
        result("Warnings") = "": result("RecoveryRequired") = False
        result("RecoveryScope") = "": result("OutputState") = "UNTOUCHED"
        Exit Sub
    End If
    result("ErrorCode") = mLastErrorCode: result("ErrorMessage") = mLastErrorMessage
    result("Severity") = mSeverity: result("ErrorStage") = mErrorStage
    result("NativeErrorNumber") = mNativeNumber: result("NativeErrorSource") = mNativeSource
    result("NativeErrorDescription") = mNativeDescription: result("Warnings") = mWarnings
    result("RecoveryRequired") = (mSeverity = 3): result("RecoveryScope") = mRecoveryScope
    If Len(mCommitState) = 0 Then result("OutputState") = "UNTOUCHED" Else result("OutputState") = mCommitState
End Sub

Private Function CreateEmptyResult() As Object
    Dim result As Object
    Set result = CreateObject("Scripting.Dictionary")
    result("Success") = False: result("ReadSucceeded") = False: result("WriteSucceeded") = False
    result("PdfPath") = "": result("Text") = "": result("PageCount") = 0&
    result("RawRows") = Empty
    Set result("Tables") = New Collection: Set result("TableInfo") = New Collection
    Set result("Regions") = New Collection: result("LicenseText") = ""
    result("WorkbookName") = "": result("SheetName") = "": result("OutputMode") = 0&
    Set CreateEmptyResult = result
End Function

Private Function ReaderFinalizeResult(ByVal result As Object, ByVal operation As ReaderOperation, _
        ByVal cleanPath As String) As Object
    Dim completed As Boolean, number As Long, source As String, description As String
    On Error GoTo Unavailable
    result("PdfPath") = cleanPath
    result("WriteSucceeded") = (mCommitState = "PUBLISHED")
    completed = CBool(result("ReadSucceeded")) And (operation = READ_DATA Or CBool(result("WriteSucceeded")))
    If Not completed And mSeverity < 2 Then
        ReaderRecordFailure "UNEXPECTED_ERROR", "Could not retrieve the extraction result.", mCurrentStage, 0, "", ""
    End If
    result("Success") = (completed And mSeverity < 2)
    ReaderCopyDiagnostics result
    Set ReaderFinalizeResult = result
    Exit Function
Unavailable:
    number = Err.Number: source = Err.Source: description = Err.Description
    ReaderRecordFailure "UNEXPECTED_ERROR", "The return data could not be created.", "RETURN_RESULT", number, source, description
End Function

Private Sub RaiseReaderError(ByVal code As String, ByVal message As String)
    Err.Raise READER_ERROR, MODULE_NAME & "." & code, message
End Sub

Private Sub ResolveRuntimeError(ByVal number As Long, ByVal description As String, ByVal source As String, _
    ByVal fallbackCode As String, ByRef outCode As String, ByRef outMsg As String)
    If number = 18 Then
        outCode = "CANCELLED": outMsg = "PDF extraction was interrupted."
    ElseIf number = READER_ERROR And Left$(source, Len(MODULE_NAME) + 1) = MODULE_NAME & "." Then
        outCode = Mid$(source, Len(MODULE_NAME) + 2): outMsg = description
    Else
        outCode = fallbackCode
        outMsg = "An error occurred during processing (" & CStr(number) & "): " & description
    End If
End Sub

Private Sub AppendDetail(ByRef target As String, ByVal value As String)
    If Len(target) > 0 Then target = target & vbCrLf
    target = target & value
End Sub

Private Sub ReaderBlockOutput(ByVal recoveryMessage As String)
    mRecoveryOutput = recoveryMessage
    ReaderRecordFailure "OUTPUT_RECOVERY_REQUIRED", recoveryMessage, "ROLLBACK", 0, "", "", 3, "WORKBOOK"
End Sub
Private Function NowMs() As Double
    NowMs = CDbl(Timer) * 1000#
End Function

Private Function ElapsedMs(ByVal startMs As Double, ByVal endMs As Double) As Double
    ElapsedMs = endMs - startMs
    If ElapsedMs < 0# Then ElapsedMs = ElapsedMs + 86400000#
End Function

Private Sub PQTimerLog(ByVal sectionName As String, ByVal startMs As Double)
    If PQ_DEBUG_TIMING Then Debug.Print MODULE_NAME & " " & sectionName & ": " & _
        Format$(ElapsedMs(startMs, NowMs()), "0") & " ms"
End Sub

' Query execution owns one temporary workbook and attempts to close it once.
Private Sub ReadPdfCore( _
    ByVal cleanPath As String, _
    ByVal maxRows As Long, ByVal maxCols As Long, ByVal maxCells As Double, _
    ByRef doc As ReaderDocument)

    Dim rawData As Variant
    Dim number As Long, source As String, description As String
    Dim code As String, message As String
    Dim t As Double
    If Not ExecutePdfPowerQuery(cleanPath, maxRows, maxCols, maxCells, rawData) Then Exit Sub
    If mSeverity >= 2 Then Exit Sub
    On Error GoTo Failed
    ReaderSetStage "PARSE_DATA"
    ReaderCheckCancel
    If PQ_DEBUG_TIMING Then t = NowMs()
    ParsePowerQueryData rawData, doc, maxRows, maxCols, maxCells
    PQTimerLog "ParsePowerQueryData", t
    Exit Sub
Failed:
    number = Err.Number: source = Err.Source: description = Err.Description
    ResolveRuntimeError number, description, source, "INVALID_RESULT", code, message
    ReaderRecordFailure code, message, "PARSE_DATA", number, source, description
End Sub

Private Function ExecutePdfPowerQuery( _
    ByVal pdfPath As String, _
    ByVal maxRows As Long, ByVal maxCols As Long, ByVal maxCells As Double, _
    ByRef outData As Variant) As Boolean

    Dim wsTemp As Worksheet, lo As ListObject
    Dim useImpl13 As Boolean, refreshOK As Boolean, attempt As Long
    Dim number As Long, source As String, description As String, t As Double
    Dim code As String, message As String, stage As String

    On Error GoTo Failed
    stage = "PQ_CREATE_TEMP"
    ReaderSetStage "READ_PDF"
    ReaderCheckCancel
    If PQ_DEBUG_TIMING Then t = NowMs()
    Set wsTemp = PQOpenTemp()
    PQTimerLog "OpenTemp", t
    useImpl13 = True
    For attempt = 1 To 2
        stage = "PQ_CREATE_QUERY"
        If PQ_DEBUG_TIMING Then t = NowMs()
        If attempt > 1 Then CleanupTempQueryArtifacts mReadBook, wsTemp, lo
        Set lo = PQCreateQuery(wsTemp, BuildPdfMCode(pdfPath, useImpl13, maxRows, maxCols, maxCells))
        PQTimerLog "CreateQuery", t
        stage = "PQ_REFRESH"
        ReaderCheckCancel
        If PQ_DEBUG_TIMING Then t = NowMs()
        refreshOK = False
        On Error Resume Next
        Err.Clear
        refreshOK = lo.QueryTable.Refresh(BackgroundQuery:=False)
        number = Err.Number: source = Err.Source: description = Err.Description
        Err.Clear
        On Error GoTo Failed
        PQTimerLog "Refresh", t
        If number = 18 Then Err.Raise number, source, description
        If number = 0 Then
            If Not refreshOK Then
                ReaderRecordFailure "CANCELLED", "Power Query extraction was cancelled.", stage, 0, "", ""
                GoTo Cleanup
            End If
            Exit For
        End If
        If attempt = 1 And useImpl13 And IsImpl13UnsupportedError(description) Then
            ReaderWarn "Retrying with Power Query compatibility options (" & CStr(number) & "): " & source & ": " & description
            useImpl13 = False
        Else
            ClassifyPowerQueryError number, description, code, message
            ReaderRecordFailure code, message, stage, number, source, description
            GoTo Cleanup
        End If
    Next attempt

    stage = "PQ_VALIDATE_TRANSFER"
    ReaderCheckCancel
    If PQ_DEBUG_TIMING Then t = NowMs()
    PQReadTransfer lo, maxRows, maxCols, maxCells, outData
    PQTimerLog "Transfer", t
    ExecutePdfPowerQuery = True

Cleanup:
    If PQ_DEBUG_TIMING Then t = NowMs()
    ' Cleanup continues even when cancellation protection itself fails.
    On Error Resume Next
    Err.Clear
    ReaderBeginCritical
    number = Err.Number: source = Err.Source: description = Err.Description
    Err.Clear
    On Error GoTo 0
    If number <> 0 Then
        ReaderRecordFailure "CLEANUP_FAILED", "Could not protect cleanup from cancellation.", "PQ_CLEANUP", number, source, description, 3, "MODULE_SESSION"
        ExecutePdfPowerQuery = False
    End If
    Set lo = Nothing
    Set wsTemp = Nothing
    mReadCloseAttempted = True
    If Not ReaderCloseOwnedWorkbook(mReadBook, "temporary PDF reading workbook") Then ExecutePdfPowerQuery = False
    ReaderEndCritical
    PQTimerLog "CloseTemp", t
    If Not ExecutePdfPowerQuery Then outData = Empty
    Exit Function

Failed:
    number = Err.Number: source = Err.Source: description = Err.Description
    If number = READER_ERROR Or number = 18 Then
        ResolveRuntimeError number, description, source, "PQ_REFRESH_ERROR", code, message
    Else
        ClassifyPowerQueryError number, description, code, message
    End If
    ReaderRecordFailure code, message, stage, number, source, description
    ExecutePdfPowerQuery = False
    Resume Cleanup
End Function

Private Function PQOpenTemp() As Worksheet
    Dim number As Long, source As String, description As String
    Set mReadBook = Application.Workbooks.Add(xlWBATWorksheet)
    ' Optional settings affect only this owned workbook.
    On Error Resume Next
    Err.Clear
    mReadBook.Queries.FastCombine = True
    number = Err.Number: source = Err.Source: description = Err.Description
    Err.Clear
    On Error GoTo 0
    If number = 18 Then Err.Raise number, source, description
    If number <> 0 Then ReaderWarn "Could not change the temporary workbook Power Query setting (" & CStr(number) & "): " & source & ": " & description

    On Error Resume Next
    Err.Clear
    mReadBook.Windows(1).Visible = False
    number = Err.Number: source = Err.Source: description = Err.Description
    Err.Clear
    On Error GoTo 0
    If number = 18 Then Err.Raise number, source, description
    If number <> 0 Then ReaderWarn "Could not hide the temporary workbook (" & CStr(number) & "): " & source & ": " & description
    Set PQOpenTemp = mReadBook.Worksheets(1)
End Function

Private Function PQCreateQuery(ByVal wsTemp As Worksheet, ByVal formula As String) As ListObject
    Dim lo As ListObject
    mReadBook.Queries.Add Name:=TEMP_QUERY_NAME, Formula:=formula
    Set lo = wsTemp.ListObjects.Add( _
        SourceType:=0, _
        Source:="OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location=" & TEMP_QUERY_NAME & ";Extended Properties=""""", _
        Destination:=wsTemp.Range("A1"))
    With lo.QueryTable
        .CommandType = xlCmdSql
        .CommandText = Array("SELECT * FROM [" & TEMP_QUERY_NAME & "]")
        .RowNumbers = False
        .FillAdjacentFormulas = False
        .PreserveFormatting = True
        .RefreshOnFileOpen = False
        .BackgroundQuery = False
        .RefreshStyle = xlOverwriteCells
        .SavePassword = False
        .SaveData = True
        .AdjustColumnWidth = False
        .RefreshPeriod = 0
        .PreserveColumnInfo = True
    End With
    Set PQCreateQuery = lo
End Function

Private Sub PQReadTransfer(ByVal lo As ListObject, ByVal maxRows As Long, _
        ByVal maxCols As Long, ByVal maxCells As Double, ByRef outData As Variant)
    Dim rowCount As Long, colCount As Long, body As Range
    If lo.QueryTable.FetchedRowOverflow Then RaiseReaderError "PDF_TOO_LARGE", "Power Query output exceeds the worksheet row limit."
    rowCount = lo.ListRows.Count
    colCount = lo.ListColumns.Count
    PQCheckShape rowCount, colCount, maxRows, maxCols, maxCells
    If rowCount = 0 Then Exit Sub
    Set body = lo.DataBodyRange
    If body Is Nothing Then RaiseReaderError "INVALID_PQ_SCHEMA", "The Power Query data range is missing."
    outData = body.Value2
End Sub

Private Sub CleanupTempQueryArtifacts(ByVal wbTemp As Workbook, ByVal wsTemp As Worksheet, ByRef lo As ListObject)
    Dim i As Long
    If Not lo Is Nothing Then
        lo.Delete
        Set lo = Nothing
    End If
    For i = wbTemp.Connections.Count To 1 Step -1
        wbTemp.Connections(i).Delete
    Next i
    For i = wbTemp.Queries.Count To 1 Step -1
        wbTemp.Queries(i).Delete
    Next i
    wsTemp.UsedRange.Clear
End Sub

Private Sub ClassifyPowerQueryError(ByVal errNum As Long, ByVal errDesc As String, ByRef outCode As String, ByRef outMsg As String)
    Dim low As String
    Dim candidateCode As Variant
    low = LCase$(errDesc)
    For Each candidateCode In Array("CELL_TEXT_TOO_LONG", "PDF_TOO_LARGE", "INVALID_PQ_SCHEMA", "INVALID_PQ_DATA")
        If InStr(1, errDesc, "PDFPQ:" & CStr(candidateCode), vbTextCompare) > 0 Then
            outCode = CStr(candidateCode)
            Select Case CStr(candidateCode)
                Case "CELL_TEXT_TOO_LONG"
                    outMsg = "A PDF cell exceeds the transfer text limit. Text will not be truncated."
                Case "PDF_TOO_LARGE"
                    outMsg = "The extracted PDF data exceeds the row, column, cell or character limit."
                Case "INVALID_PQ_SCHEMA"
                    outMsg = "The Power Query output has an unexpected format."
                Case Else
                    outMsg = "Power Query text data contains extraction errors."
            End Select
            outMsg = outMsg & vbCrLf & errDesc
            Exit Sub
        End If
    Next candidateCode
    If InStr(low, "credential") > 0 Or InStr(low, "authentication") > 0 Or _
           InStr(low, "sign in") > 0 Or InStr(low, (ChrW$(&H8CC7&) & ChrW$(&H683C&) & ChrW$(&H60C5&) & ChrW$(&H5831&))) > 0 Or _
           InStr(low, (ChrW$(&H8A8D&) & ChrW$(&H8A3C&))) > 0 Or InStr(low, (ChrW$(&H30B5&) & ChrW$(&H30A4&) & ChrW$(&H30F3&) & ChrW$(&H30A4&) & ChrW$(&H30F3&))) > 0 Then
        outCode = "PQ_CREDENTIAL_REQUIRED"
        outMsg = "Power Query requires credentials. In Excel, open a PDF from the same location once using Data > Get Data > From File > From PDF, then configure its credentials."
    ElseIf InStr(low, "formula.firewall") > 0 Or InStr(low, "privacy") > 0 Or InStr(low, (ChrW$(&H30D7&) & ChrW$(&H30E9&) & ChrW$(&H30A4&) & ChrW$(&H30D0&) & ChrW$(&H30B7&) & ChrW$(&H30FC&))) > 0 Then
        outCode = "PQ_PRIVACY_BLOCKED"
        outMsg = "Power Query privacy levels are blocking extraction. Check the privacy level settings for the data sources."
    ElseIf InStr(low, "password") > 0 Or InStr(low, "encrypted") > 0 Or InStr(low, (ChrW$(&H30D1&) & ChrW$(&H30B9&) & ChrW$(&H30EF&) & ChrW$(&H30FC&) & ChrW$(&H30C9&))) > 0 Then
        outCode = "PDF_ENCRYPTED"
        outMsg = "Password-protected PDFs cannot be read."
    ElseIf (InStr(low, "pdf.tables") > 0) And _
           (InStr(low, "wasn't recognized") > 0 Or InStr(low, "not recognized") > 0 Or _
            InStr(low, (ChrW$(&H8A8D&) & ChrW$(&H8B58&) & ChrW$(&H3055&) & ChrW$(&H308C&) & ChrW$(&H307E&) & ChrW$(&H305B&) & ChrW$(&H3093&))) > 0 Or InStr(low, (ChrW$(&H8A8D&) & ChrW$(&H8B58&) & ChrW$(&H3067&) & ChrW$(&H304D&) & ChrW$(&H307E&) & ChrW$(&H305B&) & ChrW$(&H3093&))) > 0) Then
        outCode = "PQ_UNSUPPORTED"
        outMsg = "This version of Excel does not support Power Query PDF extraction (Pdf.Tables)."
    ElseIf InStr(low, "access to the path") > 0 Or InStr(low, "access is denied") > 0 Or InStr(low, (ChrW$(&H30A2&) & ChrW$(&H30AF&) & ChrW$(&H30BB&) & ChrW$(&H30B9&) & ChrW$(&H304C&) & ChrW$(&H62D2&) & ChrW$(&H5426&))) > 0 Then
        outCode = "ACCESS_DENIED"
        outMsg = "Cannot access the PDF or a location required for extraction."
    Else
        outCode = "PQ_REFRESH_ERROR"
        outMsg = "Power Query could not read the PDF."
    End If
    outMsg = outMsg & " (" & CStr(errNum) & "): " & errDesc
End Sub

Private Function IsImpl13UnsupportedError(ByVal errDesc As String) As Boolean
    Dim low As String
    low = LCase$(errDesc)
    If InStr(low, "implementation") = 0 Then Exit Function
    IsImpl13UnsupportedError = (InStr(low, "not supported") > 0 Or InStr(low, "unsupported") > 0 Or _
        InStr(low, "not valid") > 0 Or InStr(low, "not a valid") > 0 Or _
        InStr(low, "invalid option") > 0 Or InStr(low, "valid options are") > 0 Or _
        InStr(low, (ChrW$(&H30B5&) & ChrW$(&H30DD&) & ChrW$(&H30FC&) & ChrW$(&H30C8&) & ChrW$(&H3055&) & ChrW$(&H308C&))) > 0 Or InStr(low, (ChrW$(&H6709&) & ChrW$(&H52B9&) & ChrW$(&H306A&) & ChrW$(&H30AA&) & ChrW$(&H30D7&) & ChrW$(&H30B7&) & ChrW$(&H30E7&) & ChrW$(&H30F3&))) > 0 Or InStr(low, (ChrW$(&H7121&) & ChrW$(&H52B9&) & ChrW$(&H306A&) & ChrW$(&H30AA&) & ChrW$(&H30D7&) & ChrW$(&H30B7&) & ChrW$(&H30E7&) & ChrW$(&H30F3&))) > 0)
End Function
Private Function ReaderChoosePdf() As String
    Dim picker As Object, number As Long, source As String, description As String
    On Error GoTo Failed
    ReaderChoosePdf = ""
    mCurrentStage = "SELECT_FILE"
    Set picker = Application.FileDialog(3)
    With picker
        .Title = "Select a PDF file to read"
        .AllowMultiSelect = False
        .Filters.Clear
        .Filters.Add "PDF files", "*.pdf"
        If .Show = -1 Then ReaderChoosePdf = Trim$(CStr(.SelectedItems(1)))
    End With
    If Len(ReaderChoosePdf) = 0 Then
        ReaderRecordFailure "CANCELLED", "PDF selection was cancelled.", "SELECT_FILE", 0, "", ""
    End If
    Exit Function
Failed:
    number = Err.Number: source = Err.Source: description = Err.Description
    If number = 18 Then
        ReaderRecordFailure "CANCELLED", "PDF selection was interrupted.", "SELECT_FILE", number, source, description
    Else
        ReaderRecordFailure "DIALOG_ERROR", "Could not open the file selection dialog (" & CStr(number) & "): " & description, _
            "SELECT_FILE", number, source, description
    End If
End Function

Private Function ResolvePathArgument(ByVal rawArg As Variant, ByRef outPath As String) As Boolean
    Dim value As Variant
    Dim number As Long, source As String, description As String
    On Error GoTo Invalid
    outPath = ""
    If IsArray(rawArg) Then Exit Function
    If IsObject(rawArg) Then
        If TypeName(rawArg) <> "Range" Then Exit Function
        If rawArg.Cells.CountLarge <> 1 Then Exit Function
        value = rawArg.Value2
    Else
        value = rawArg
    End If
    If IsError(value) Or IsNull(value) Or IsEmpty(value) Then Exit Function
    If VarType(value) <> vbString Then Exit Function
    outPath = Trim$(CStr(value))
    If Len(outPath) = 0 Or InStr(1, outPath, vbNullChar, vbBinaryCompare) > 0 Then Exit Function
    ResolvePathArgument = True
    Exit Function
Invalid:
    number = Err.Number: source = Err.Source: description = Err.Description
    If number = 18 Then Err.Raise number, source, description
    ReaderRecordFailure "EMPTY_PATH", "Specify a nonempty PDF file path.", "VALIDATE_PATH", number, source, description
End Function

Private Function ValidatePdfFilePath(ByRef cleanPath As String, ByRef outCode As String, ByRef outMsg As String) As Boolean
    Dim absolutePath As Boolean, fso As Object
    Dim serverEnd As Long, shareEnd As Long
    Dim number As Long, source As String, description As String
    On Error GoTo InvalidPath
    outCode = "": outMsg = ""
    If Len(cleanPath) = 0 Then
        outCode = "EMPTY_PATH"
        outMsg = "The PDF path is empty or invalid."
        Exit Function
    End If
    If InStr(1, cleanPath, vbNullChar, vbBinaryCompare) > 0 Or _
       InStr(1, cleanPath, vbCr, vbBinaryCompare) > 0 Or _
       InStr(1, cleanPath, vbLf, vbBinaryCompare) > 0 Or _
       InStr(1, cleanPath, "://", vbBinaryCompare) > 0 Then
        outCode = "INVALID_PATH"
        outMsg = "Specify an absolute local path or a UNC path. URLs are not supported."
        Exit Function
    End If

    ' Validate the original form before normalization makes a relative path absolute.
    If Len(cleanPath) >= 3 Then
        absolutePath = (Left$(cleanPath, 1) Like "[A-Za-z]") And (Mid$(cleanPath, 2, 2) = ":\")
    End If
    If Not absolutePath And Left$(cleanPath, 2) = "\\" Then
        If Left$(cleanPath, 4) <> "\\?\" And Left$(cleanPath, 4) <> "\\.\" And Left$(cleanPath, 3) <> "\\\" Then
            serverEnd = InStr(3, cleanPath, "\", vbBinaryCompare)
            If serverEnd > 3 Then
                shareEnd = InStr(serverEnd + 1, cleanPath, "\", vbBinaryCompare)
                absolutePath = (shareEnd > serverEnd + 1 And shareEnd < Len(cleanPath))
            End If
        End If
    End If
    If Not absolutePath Then
        outCode = "INVALID_PATH"
        outMsg = "Specify an absolute path beginning with a drive letter or a standard UNC path containing a server and share name."
        Exit Function
    End If
    Set fso = GetFso()
    cleanPath = fso.GetAbsolutePathName(cleanPath)
    If StrComp(fso.GetExtensionName(cleanPath), "pdf", vbTextCompare) <> 0 Then
        outCode = "INVALID_EXTENSION"
        outMsg = "Specify a PDF file (.pdf): " & cleanPath
        Exit Function
    End If
    If Not fso.FileExists(cleanPath) Then
        outCode = "FILE_NOT_FOUND"
        outMsg = "PDF file not found: " & cleanPath
        Exit Function
    End If
    ValidatePdfFilePath = True
    Exit Function
InvalidPath:
    number = Err.Number: source = Err.Source: description = Err.Description
    If number = 18 Then
        ResolveRuntimeError number, description, source, "INVALID_PATH", outCode, outMsg
    Else
        outCode = "INVALID_PATH"
        outMsg = "The PDF path could not be checked (" & CStr(number) & "): " & description
    End If
    ReaderRecordFailure outCode, outMsg, "VALIDATE_PATH", number, source, description
End Function

Private Function IsWorksheetFormulaCall() As Boolean
    IsWorksheetFormulaCall = (TypeName(Application.Caller) = "Range")
End Function
Private Function ReaderHasOtherVisibleSheet(ByVal wb As Workbook, ByVal targetName As String) As Boolean
    Dim sh As Object
    For Each sh In wb.Sheets
        If sh.Visible = xlSheetVisible Then
            If StrComp(CStr(sh.Name), targetName, vbTextCompare) <> 0 Then
                ReaderHasOtherVisibleSheet = True
                Exit Function
            End If
        End If
    Next sh
End Function

Private Function GetFso() As Object
    Set GetFso = CreateObject("Scripting.FileSystemObject")
End Function

Private Function JoinStringSlice(ByRef arr() As String, ByVal Count As Long, ByVal delimiter As String) As String
    Dim i As Long
    Dim totalLen As Long
    Dim delimLen As Long
    Dim pos As Long
    Dim buf As String
    Dim partLen As Long

    If Count <= 0 Then Exit Function
    If Count = 1 Then
        JoinStringSlice = arr(1)
        Exit Function
    End If

    delimLen = Len(delimiter)
    For i = 1 To Count
        totalLen = totalLen + Len(arr(i))
    Next i
    totalLen = totalLen + delimLen * (Count - 1)
    If totalLen <= 0 Then Exit Function

    buf = Space$(totalLen)
    pos = 1
    For i = 1 To Count
        If i > 1 And delimLen > 0 Then
            Mid$(buf, pos, delimLen) = delimiter
            pos = pos + delimLen
        End If
        partLen = Len(arr(i))
        If partLen > 0 Then
            Mid$(buf, pos, partLen) = arr(i)
            pos = pos + partLen
        End If
    Next i

    JoinStringSlice = buf
End Function
' Count before allocating. Metadata never replaces or normalizes the source string.
Private Function ReaderHasValue(ByVal value As String) As Boolean
    Dim i As Long
    For i = 1 To Len(value)
        Select Case AscW(Mid$(value, i, 1)) And &HFFFF&
            Case 9 To 13, 32, 133, 160, 5760, 8192 To 8202, 8232, 8233, 8239, 8287, 12288, 65279
            Case Else
                ReaderHasValue = True
                Exit Function
        End Select
    Next
End Function

Private Sub ReaderAddCell(ByRef rows As Variant, ByRef n As Long, ByVal value As String, _
        ByVal page As Long, ByVal tableIndex As Long, ByVal sourceRow As Long, ByVal sourceCol As Long)
    If Not ReaderHasValue(value) Then Exit Sub
    n = n + 1
    If n > READER_OUTPUT_MAX_ROWS - 8 Then ReaderCheckOutputSize n + 8, 5
    If IsEmpty(rows) Then Exit Sub
    rows(n + 8, 1) = value
    If page > 0 Then rows(n + 8, 2) = page
    If tableIndex > 0 Then rows(n + 8, 3) = tableIndex
    If sourceRow > 0 Then rows(n + 8, 4) = sourceRow
    If sourceCol > 0 Then rows(n + 8, 5) = sourceCol
End Sub

Private Sub ReaderAllocateCells(ByRef data As Variant, ByRef n As Long)
    If n = 0 Then RaiseReaderError "NO_TEXT_EXTRACTED", "No nonblank cells to output."
    ReaderCheckOutputSize n + 8, 5
    ReDim data(1 To n + 8, 1 To 5)
    n = 0
End Sub

Private Sub ReaderFlatHeaders(ByRef data As Variant, ByVal mode As PDF_OutputMode)
    data(8, 2) = "Page"
    If mode = PDF_OUTPUT_CELLS Then
        data(2, 1) = "PDF cells " & MODULE_VERSION
        data(6, 1) = "One nonblank cell per row."
        data(8, 1) = "Value": data(8, 3) = "Table number": data(8, 4) = "Source row": data(8, 5) = "Source column"
    Else
        data(2, 1) = "Extracted PDF Text " & MODULE_VERSION
        data(6, 1) = "One extracted line per row."
        data(8, 1) = "Text": data(8, 3) = "Row": data(8, 4) = "Status"
    End If
End Sub

Private Function ReaderColumnWidths(ByVal cols As Long) As Variant
    If cols = 5 Then
        ReaderColumnWidths = Array(90#, 10#, 12#, 10#, 10#)
    Else
        ReaderColumnWidths = Array(90#, 9#, 10#, 14#)
    End If
End Function
' Page grids contain both text and tables. Do not append the table copies.
Private Sub EnginePlanCells(ByRef doc As ReaderDocument, ByRef rows As Variant)
    PQCollectCells doc.RawRows, doc.Tables, rows
End Sub

Private Sub PQCollectCells(ByRef raw As Variant, ByVal tables As Collection, ByRef rows As Variant)
    Dim n As Long, pass As Long, r As Long, c As Long
    Dim page As Long, pageLine As Long, tableIndex As Long, grid As Variant
    For pass = 1 To 2
        If pass = 2 Then ReaderAllocateCells rows, n
        page = 0: pageLine = 0: tableIndex = 0
        If IsArray(raw) Then
            For r = 1 To UBound(raw, 1)
                If (r And &HFF&) = 0 Then ReaderCheckCancel
                If page <> CLng(raw(r, 1)) Then page = CLng(raw(r, 1)): pageLine = 0
                pageLine = pageLine + 1
                For c = 2 To UBound(raw, 2)
                    ReaderAddCell rows, n, SafeStr(raw(r, c)), page, 0, pageLine, c - 1
                Next
            Next
        Else
            For tableIndex = 1 To tables.Count
                grid = tables(tableIndex)
                For r = 1 To UBound(grid, 1)
                    If (r And &HFF&) = 0 Then ReaderCheckCancel
                    For c = 1 To UBound(grid, 2)
                        ReaderAddCell rows, n, SafeStr(grid(r, c)), 0, tableIndex, r, c
                    Next
                Next
            Next
        End If
    Next
    If IsArray(raw) Then PQMarkTableCells rows, tables
End Sub

' Power Query does not expose reliable page offsets for every table.
' Use an unambiguous anchor and verify the whole run before adding table coordinates.
Private Sub PQMarkTableCells(ByRef rows As Variant, ByVal tables As Collection)
    Dim index As Object, grid As Variant, value As String, r As Long, c As Long
    Dim i As Long, j As Long, start As Long, count As Long, t As Long, prior As Long
    Dim rr() As Long, cc() As Long
    If tables.Count = 0 Then Exit Sub
    Set index = CreateObject("Scripting.Dictionary")
    prior = 8
    For i = 9 To UBound(rows, 1)
        value = CStr(rows(i, 1))
        If index.Exists(value) Then index(value) = 0 Else index.Add value, i
    Next
    For t = 1 To tables.Count
        grid = tables(t): start = 0: count = 0
        ReaderCheckCancel
        For r = 1 To UBound(grid, 1)
            For c = 1 To UBound(grid, 2)
                value = SafeStr(grid(r, c))
                If ReaderHasValue(value) Then
                    count = count + 1
                    If start = 0 And index.Exists(value) Then
                        If index(value) > 0 Then start = CLng(index(value)) - count + 1
                    End If
                End If
            Next
        Next
        If start <= prior Or count = 0 Or start + count - 1 > UBound(rows, 1) Then GoTo NextTable
        ReDim rr(1 To count): ReDim cc(1 To count): j = 0
        For r = 1 To UBound(grid, 1)
            For c = 1 To UBound(grid, 2)
                value = SafeStr(grid(r, c))
                If ReaderHasValue(value) Then
                    i = start + j
                    If rows(i, 2) <> rows(start, 2) Then GoTo NextTable
                    If StrComp(CStr(rows(i, 1)), value, vbBinaryCompare) <> 0 Then GoTo NextTable
                    j = j + 1: rr(j) = r: cc(j) = c
                End If
            Next
        Next
        For j = 1 To count
            i = start + j - 1
            rows(i, 3) = t: rows(i, 4) = rr(j): rows(i, 5) = cc(j)
        Next
        prior = start + count - 1
NextTable:
    Next
End Sub

Private Function ParsePageNumber(ByVal idStr As String, ByVal fallbackNo As Long) As Long
    Dim i As Long
    Dim code As Integer
    Dim digits As String

    For i = 1 To Len(idStr)
        code = AscW(Mid$(idStr, i, 1))
        If code >= 48 And code <= 57 Then
            digits = digits & ChrW$(code)
            If Len(digits) > 9 Then
                ParsePageNumber = fallbackNo
                Exit Function
            End If
        ElseIf Len(digits) > 0 Then
            Exit For
        End If
    Next i

    If Len(digits) > 0 Then
        ParsePageNumber = CLng(digits)
    Else
        ParsePageNumber = fallbackNo
    End If
End Function

Private Function SafeStr(ByVal v As Variant) As String
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then
        SafeStr = ""
    Else
        SafeStr = CStr(v)
    End If
End Function
' ==============================================================================
' Power Query transfer schema: Kind / Id / Name / original column count / Column1...
' Retain one row for empty pages; reject excessive cell length or result size without truncation.
' ==============================================================================
Private Function BuildPdfMCode( _
    ByVal pdfPath As String, _
    ByVal useImpl13 As Boolean, _
    ByVal maxRows As Long, ByVal maxCols As Long, ByVal maxCells As Double) As String

    Dim escapedPath As String
    Dim pdfCall As String

    escapedPath = Replace$(pdfPath, "#(", "#(#)(")
    escapedPath = Replace$(escapedPath, """", """""")
    If useImpl13 Then
        pdfCall = "Pdf.Tables(File.Contents(""" & escapedPath & """), [Implementation=""1.3""])"
    Else
        pdfCall = "Pdf.Tables(File.Contents(""" & escapedPath & """))"
    End If
    Dim queryLines(0 To 56) As String
    queryLines(0) = "let"
    queryLines(1) = "    Source = " & pdfCall & ","
    queryLines(2) = "    RawCols = if Table.HasColumns(Source, {""Kind"", ""Data""}) then"
    queryLines(3) = "        Table.SelectColumns(Source, {""Id"", ""Name"", ""Kind"", ""Data""}, MissingField.UseNull)"
    queryLines(4) = "        else Reject(""INVALID_PQ_SCHEMA"", ""Missing Kind or Data column""),"
    queryLines(5) = "    SelectedRows = Table.SelectRows(RawCols, each [Kind] = ""Page"" or [Kind] = ""Table""),"
    queryLines(6) = "    MaxRows = " & CStr(maxRows) & ","
    queryLines(7) = "    MaxColumns = " & CStr(maxCols) & ","
    queryLines(8) = "    MaxCells = " & Trim$(Str$(maxCells)) & ","
    queryLines(9) = "    MaxTextUnits = " & CStr(MAX_PQ_TEXT_CHARS) & ","
    queryLines(10) = "    MaxCellUnits = " & CStr(EXCEL_MAX_CELL_CHARS) & ","
    queryLines(11) = "    Reject = (code as text, detail as text) => error Error.Record(code, ""PDFPQ:"" & code & "": "" & detail, null),"
    queryLines(12) = "    CellText = (v as any) as text => try (if v = null then """" else Text.From(v)) otherwise Reject(""INVALID_PQ_DATA"", ""PDF cell contains an unreadable value""),"
    queryLines(13) = "    UnitLength = if (try Text.Length(Character.FromNumber(128512)) otherwise 0) = 2 then Text.Length"
    queryLines(14) = "        else ((s as text) as number => Binary.Length(Text.ToBinary(s, TextEncoding.Unicode, false)) / 2),"
    queryLines(15) = "    CheckedLength = (s as text) as number =>"
    queryLines(16) = "        let n = UnitLength(s)"
    queryLines(17) = "        in if n > MaxCellUnits then Reject(""CELL_TEXT_TOO_LONG"", ""A PDF cell exceeds the Excel transfer limit; no text was truncated"") else n,"
    queryLines(18) = "    Normalize = (item as record) as record =>"
    queryLines(19) = "        let"
    queryLines(20) = "            kind = Text.From(item[Kind]),"
    queryLines(21) = "            originalId = try CellText(item[Id]) otherwise Reject(""INVALID_PQ_DATA"", ""PDF item Id contains an unreadable value""),"
    queryLines(22) = "            itemName = try CellText(item[Name]) otherwise Reject(""INVALID_PQ_DATA"", ""PDF item Name contains an unreadable value""),"
    queryLines(23) = "            itemId = if originalId <> """" then originalId else if itemName <> """" then itemName else Reject(""INVALID_PQ_SCHEMA"", ""Missing PDF item identity""),"
    queryLines(24) = "            sourceTable = if (try Value.Is(item[Data], type table) otherwise false) then item[Data] else Reject(""INVALID_PQ_SCHEMA"", ""PDF Data is not a table""),"
    queryLines(25) = "            width = Int64.From(Table.ColumnCount(sourceTable)),"
    queryLines(26) = "            rawRows = List.Buffer(List.FirstN(Table.ToRows(sourceTable), MaxRows + 1)),"
    queryLines(27) = "            count = List.Count(rawRows),"
    queryLines(28) = "            outputCount = if count = 0 then 1 else count,"
    queryLines(29) = "            rows = List.Buffer(List.Transform(rawRows, (row) => List.Buffer(List.Transform(row, each try CellText(_) otherwise Reject(""INVALID_PQ_DATA"", ""PDF cell contains an unreadable value""))))),"
    queryLines(30) = "            dataUnits = if width = 0 or count = 0 then 0 else"
    queryLines(31) = "                List.Sum(List.Transform(rows, (row) => List.Sum(List.Transform(row, CheckedLength)))),"
    queryLines(32) = "            textUnits = (CheckedLength(itemId) + CheckedLength(itemName)) * outputCount + dataUnits"
    queryLines(33) = "        in"
    queryLines(34) = "            [Kind = kind, Id = itemId, Name = itemName, Width = width, OutputCount = outputCount, Rows = rows, TextUnits = textUnits],"
    queryLines(35) = "    Items = List.Buffer(List.Transform(Table.ToRecords(SelectedRows), Normalize)),"
    queryLines(36) = "    MaxWidth = if List.IsEmpty(Items) then 0 else List.Max(List.Transform(Items, each [Width])),"
    queryLines(37) = "    OutputCount = if List.IsEmpty(Items) then 0 else List.Sum(List.Transform(Items, each [OutputCount])),"
    queryLines(38) = "    ShapeChecked = if MaxWidth > MaxColumns or OutputCount > MaxRows or OutputCount * (MaxWidth + 4) > MaxCells then"
    queryLines(39) = "        Reject(""PDF_TOO_LARGE"", ""PDF extraction exceeds the configured row, column or cell limit"") else Items,"
    queryLines(40) = "    TextUnits = List.Sum({0} & List.Transform(ShapeChecked, each [TextUnits])),"
    queryLines(41) = "    SizeChecked = if TextUnits > MaxTextUnits then Reject(""PDF_TOO_LARGE"", ""PDF extraction exceeds the configured text limit"") else ShapeChecked,"
    queryLines(42) = "    DataNames = if MaxWidth = 0 then {} else List.Transform({1..MaxWidth}, each ""Column"" & Number.ToText(_, ""0"", ""en-US"")),"
    queryLines(43) = "    ColumnNames = {""__PQ_Kind"", ""__PQ_Id"", ""__PQ_Name"", ""__PQ_Width""} & DataNames,"
    queryLines(44) = "    Prefix = (s as text) as text => if s = """" then """" else ""|"" & s,"
    queryLines(45) = "    OutputRows = List.Combine(List.Transform(SizeChecked, (item) =>"
    queryLines(46) = "        let"
    queryLines(47) = "            rows = if List.IsEmpty(item[Rows]) then {List.Repeat({""""}, item[Width])} else item[Rows],"
    queryLines(48) = "            head = {item[Kind], Prefix(item[Id]), Prefix(item[Name]), item[Width]},"
    queryLines(49) = "            pad = List.Repeat({""""}, MaxWidth - item[Width])"
    queryLines(50) = "        in"
    queryLines(51) = "            List.Transform(rows, (row) => head & List.Transform(row, Prefix) & pad))),"
    queryLines(52) = "    TypePairs = {{""__PQ_Kind"", type text}, {""__PQ_Id"", type text}, {""__PQ_Name"", type text}, {""__PQ_Width"", Int64.Type}} & List.Transform(DataNames, each {_, type text}),"
    queryLines(53) = "    EmptyTyped = Table.TransformColumnTypes(#table(ColumnNames, {}), TypePairs),"
    queryLines(54) = "    Typed = #table(Value.Type(EmptyTyped), OutputRows)"
    queryLines(55) = "in"
    queryLines(56) = "    Typed"
    BuildPdfMCode = Join(queryLines, vbCrLf)
End Function

' ==============================================================================
Private Sub ParsePowerQueryData(ByRef raw As Variant, ByRef doc As ReaderDocument, _
        ByVal maxRows As Long, ByVal maxCols As Long, ByVal maxCells As Double)
    Dim idx As PQIndex, totalRows As Long, totalCols As Long
    If IsEmpty(raw) Then RaiseReaderError "NO_TEXT_EXTRACTED", "No text or tables could be extracted from the PDF. It may be image-only or empty."
    If Not PqGetDataBounds(raw, totalRows, totalCols) Then
        RaiseReaderError "INVALID_PQ_SCHEMA", "The Power Query transfer result is not a two-dimensional array."
    End If
    If totalRows < 1 Then RaiseReaderError "INVALID_PQ_SCHEMA", "Required Power Query transfer columns are missing."
    PQCheckShape totalRows, totalCols, maxRows, maxCols, maxCells
    PQIndexTransfer raw, totalRows, totalCols - 4, idx

    ' ReaderExecute publishes this local document only after a successful parse.
    Set doc.Tables = New Collection
    Set doc.TableInfo = New Collection
    PQBuildTables raw, idx, doc.Tables, doc.TableInfo
    If Not idx.HasPageText And doc.Tables.Count = 0 Then
        RaiseReaderError "NO_TEXT_EXTRACTED", "No text or tables could be extracted from the PDF. It may be image-only or empty."
    End If
    If idx.PageRowCount > 0 Then PQBuildPages raw, idx, doc.RawRows, doc.Text, doc.Lines
    doc.PageCount = idx.PageCount
    Erase raw
End Sub

Private Sub PQCheckShape(ByVal rowCount As Long, ByVal colCount As Long, _
        ByVal maxRows As Long, ByVal maxCols As Long, ByVal maxCells As Double)
    If colCount < 4 Then RaiseReaderError "INVALID_PQ_SCHEMA", "Power Query output is missing required columns."
    If rowCount > maxRows Or colCount > maxCols + 4 Or CDbl(rowCount) * CDbl(colCount) > maxCells Then
        RaiseReaderError "PDF_TOO_LARGE", "Power Query output exceeds the transfer limits."
    End If
End Sub

' One item per (kind, id), even if the provider interleaves rows.
Private Sub PQIndexTransfer(ByRef raw As Variant, ByVal totalRows As Long, _
        ByVal dataCols As Long, ByRef idx As PQIndex)
    Dim byId As Object, usedNos As Object, nextNo As Long, pos As Long
    Dim key As String, prior As String, kind As String, id As String, itemName As String
    Dim r As Long, width As Long, textUnits As Double, hasText As Boolean

    Set byId = CreateObject("Scripting.Dictionary")
    Set usedNos = CreateObject("Scripting.Dictionary")
    nextNo = 1
    ReDim idx.Items(1 To 16)
    ReDim idx.PageItem(1 To totalRows)
    For r = 1 To totalRows
        If (r And &HFF&) = 0 Then ReaderCheckCancel
        If VarType(raw(r, 1)) <> vbString Then RaiseReaderError "INVALID_PQ_SCHEMA", "The PDF item kind is not a string."
        kind = raw(r, 1)
        If kind <> "Page" And kind <> "Table" Then RaiseReaderError "INVALID_PQ_SCHEMA", "The PDF item kind is neither Page nor Table."
        id = PqReadCell(raw(r, 2))
        itemName = PqReadCell(raw(r, 3))
        If Len(id) = 0 Then RaiseReaderError "INVALID_PQ_SCHEMA", "The PDF item identifier is empty."
        width = PqReadWidth(raw(r, 4), dataCols)
        textUnits = textUnits + Len(id) + Len(itemName)

        key = kind & id
        If key <> prior Then
            If byId.Exists(key) Then
                pos = byId(key)
            Else
                idx.ItemCount = idx.ItemCount + 1
                pos = idx.ItemCount
                If pos > UBound(idx.Items) Then ReDim Preserve idx.Items(1 To pos * 2)
                byId.Add key, pos
                With idx.Items(pos)
                    .Id = id: .ItemName = itemName: .Width = width
                    If kind = "Page" Then
                        idx.PageCount = idx.PageCount + 1
                        .PageNo = PQAssignPage(id, idx.PageCount, usedNos, nextNo)
                        If width > idx.PageWidth Then idx.PageWidth = width
                    Else
                        Set .TableRows = New Collection
                    End If
                End With
            End If
            prior = key
        End If
        With idx.Items(pos)
            If .Width <> width Or .ItemName <> itemName Then
                If kind = "Page" Then RaiseReaderError "INVALID_PQ_SCHEMA", "Items with the same page identifier have different column counts or names."
                RaiseReaderError "INVALID_PQ_SCHEMA", "Items with the same table identifier have different column counts or names."
            End If
            If .PageNo > 0 Then
                idx.PageRowCount = idx.PageRowCount + 1
                idx.PageItem(r) = pos
                hasText = idx.HasPageText
            Else
                .TableRows.Add r
                hasText = .HasText
            End If
        End With
        PQDecodeRow raw, r, width, dataCols, textUnits, hasText
        If kind = "Page" Then idx.HasPageText = hasText Else idx.Items(pos).HasText = hasText
    Next
End Sub

Private Function PQAssignPage(ByVal id As String, ByVal fallback As Long, _
        ByVal used As Object, ByRef nextNo As Long) As Long
    Dim n As Long
    n = ParsePageNumber(id, fallback)
    If n < 1 Or used.Exists(n) Then n = nextNo
    used.Add n, True
    Do While used.Exists(nextNo)
        nextNo = nextNo + 1
    Loop
    PQAssignPage = n
End Function

Private Sub PQDecodeRow(ByRef raw As Variant, ByVal r As Long, ByVal width As Long, _
        ByVal dataCols As Long, ByRef units As Double, ByRef hasText As Boolean)
    Dim col As Long, value As String
    For col = 5 To 4 + width
        value = PqReadCell(raw(r, col))
        raw(r, col) = value
        units = units + Len(value)
        If Not hasText Then hasText = ReaderHasValue(value)
    Next
    ' Padding is never copied from the provider. Reject unexpected values and Excel errors.
    For col = 5 + width To 4 + dataCols
        If Not IsEmpty(raw(r, col)) Then
            If Len(PqReadCell(raw(r, col))) > 0 Then
                RaiseReaderError "INVALID_PQ_SCHEMA", "PDF data exists outside the declared column count."
            End If
        End If
    Next
    If units > MAX_PQ_TEXT_CHARS Then RaiseReaderError "PDF_TOO_LARGE", "The extracted PDF text exceeds the character limit."
End Sub

Private Sub PQBuildTables(ByRef raw As Variant, ByRef idx As PQIndex, _
        ByVal tables As Collection, ByVal tableInfo As Collection)
    Dim pos As Long, row As Variant, outRow As Long, col As Long
    Dim grid As Variant, meta As Object
    For pos = 1 To idx.ItemCount
        With idx.Items(pos)
            If .HasText Then
                ReaderCheckCancel
                ReDim grid(1 To .TableRows.Count, 1 To .Width)
                outRow = 0
                For Each row In .TableRows
                    outRow = outRow + 1
                    If (outRow And &HFF&) = 0 Then ReaderCheckCancel
                    For col = 1 To .Width
                        grid(outRow, col) = raw(row, col + 4)
                    Next
                Next
                tables.Add grid
                Erase grid
                Set meta = CreateObject("Scripting.Dictionary")
                meta("Id") = .Id
                meta("Name") = .ItemName
                meta("RowCount") = outRow
                meta("ColumnCount") = .Width
                tableInfo.Add meta
                Set .TableRows = Nothing
            End If
        End With
    Next
End Sub

Private Sub PQBuildPages(ByRef raw As Variant, ByRef idx As PQIndex, _
        ByRef rawRows As Variant, ByRef fullText As String, ByRef spans As Variant)
    Dim r As Long, outRow As Long, pos As Long, previous As Long, col As Long, width As Long
    Dim lines() As String, parts() As String, n As Long, count As Long, value As String
    ' One pair of Longs per source row. Never split on CRLF inside a PDF cell.
    Dim nextStart As Long
    nextStart = 1
    ReDim spans(1 To idx.PageRowCount, 1 To 2) As Long
    ReDim rawRows(1 To idx.PageRowCount, 1 To 1 + idx.PageWidth)
    ReDim lines(1 To idx.PageRowCount * 2)
    If idx.PageWidth > 0 Then ReDim parts(1 To idx.PageWidth)
    For r = 1 To UBound(idx.PageItem)
        If (r And &HFF&) = 0 Then ReaderCheckCancel
        pos = idx.PageItem(r)
        If pos > 0 Then
            outRow = outRow + 1
            rawRows(outRow, 1) = idx.Items(pos).PageNo
            width = idx.Items(pos).Width
            If previous > 0 And pos <> previous Then
                n = n + 1
                nextStart = nextStart + Len(vbCrLf)
            End If
            previous = pos
            count = 0
            For col = 1 To width
                value = raw(r, col + 4)
                rawRows(outRow, col + 1) = value
                If ReaderHasValue(value) Then count = count + 1: parts(count) = value
            Next
            For col = width + 1 To idx.PageWidth
                rawRows(outRow, col + 1) = vbNullString
            Next
            If count > 0 Then
                n = n + 1
                lines(n) = JoinStringSlice(parts, count, COLUMN_JOIN_DELIMITER)
                spans(outRow, 1) = nextStart
                spans(outRow, 2) = Len(lines(n))
                nextStart = nextStart + Len(lines(n)) + Len(vbCrLf)
            End If
        End If
    Next
    If n > 0 Then
        ReDim Preserve lines(1 To n)
        fullText = Join(lines, vbCrLf)
    End If
End Sub

Private Function PqGetDataBounds(ByRef data As Variant, ByRef rowCount As Long, ByRef colCount As Long) As Boolean
    Dim extraBound As Long
    Dim errNum As Long
    On Error GoTo Invalid
    If Not IsArray(data) Then Exit Function
    If LBound(data, 1) <> 1 Or LBound(data, 2) <> 1 Then Exit Function
    rowCount = UBound(data, 1)
    colCount = UBound(data, 2)
    On Error Resume Next
    Err.Clear
    extraBound = UBound(data, 3)
    errNum = Err.Number
    Err.Clear
    On Error GoTo 0
    If errNum = 18 Then Err.Raise 18
    PqGetDataBounds = (errNum = 9)
    Exit Function
Invalid:
    errNum = Err.Number
    If errNum = 18 Then Err.Raise 18
    PqGetDataBounds = False
End Function

Private Function PqReadWidth(ByVal value As Variant, ByVal dataColCount As Long) As Long
    Dim numericWidth As Double
    If IsError(value) Or IsNull(value) Or IsEmpty(value) Then
        RaiseReaderError "INVALID_PQ_SCHEMA", "The PDF item column count is missing."
    End If
    If IsObject(value) Or IsArray(value) Then
        RaiseReaderError "INVALID_PQ_SCHEMA", "The PDF item column count is not numeric."
    End If
    If VarType(value) = vbBoolean Or Not IsNumeric(value) Then
        RaiseReaderError "INVALID_PQ_SCHEMA", "The PDF item column count is not numeric."
    End If
    numericWidth = CDbl(value)
    If numericWidth < 0# Or numericWidth > CDbl(dataColCount) Or numericWidth <> Fix(numericWidth) Then
        RaiseReaderError "INVALID_PQ_SCHEMA", "The PDF item column count does not match the transferred columns."
    End If
    PqReadWidth = CLng(numericWidth)
End Function

Private Function PqReadCell(ByVal value As Variant) As String
    Dim s As String
    If IsError(value) Then
        RaiseReaderError "INVALID_PQ_DATA", "A Power Query transfer cell contains an error."
    End If
    If IsNull(value) Or IsEmpty(value) Then Exit Function
    If VarType(value) <> vbString Then
        RaiseReaderError "INVALID_PQ_DATA", "Excel converted a PDF text value to another data type."
    End If
    s = CStr(value)
    If Len(s) = 0 Then Exit Function
    If Left$(s, 1) <> PQ_CELL_PREFIX Then
        RaiseReaderError "INVALID_PQ_DATA", "The protective prefix for a PDF text value is missing."
    End If
    s = Mid$(s, 2)
    If Len(s) > EXCEL_MAX_CELL_CHARS Then
        RaiseReaderError "CELL_TEXT_TOO_LONG", "A PDF cell exceeds the transfer text limit. Text will not be truncated."
    End If
    PqReadCell = s
End Function
Private Sub EnginePlanRows(ByRef doc As ReaderDocument, ByRef data As Variant)
    Dim n As Long
    n = UBound(doc.RawRows, 1)
    ReaderCheckOutputSize n + 8, 4
    PQBuildLines doc, data, n
End Sub

Private Sub EnginePlanLayout(ByRef doc As ReaderDocument, ByRef plan As ReaderReport)
    Dim groups As Long
    PQBuildLayout doc.RawRows, doc.Lines, plan.Data, UBound(doc.RawRows, 1), UBound(doc.RawRows, 2) - 1, plan, groups
    plan.Data(5, 1) = CStr(doc.PageCount) & " page(s) / " & CStr(groups) & "Page area"
    plan.Data(6, 1) = "Shows Power Query columns and blanks by page. Original PDF borders and merged cells are not reproduced."
End Sub

Private Sub PQBuildLines(ByRef doc As ReaderDocument, ByRef data As Variant, ByVal n As Long)
    Dim r As Long, page As Long, first As Long, count As Long, i As Long
    Dim populated As Boolean
    ReDim data(1 To n + 8, 1 To 4)
    For r = 1 To n + 1
        If r > n Then
            page = -1
        Else
            page = CLng(doc.RawRows(r, 1))
        End If
        If r > 1 Then
            If page <> CLng(doc.RawRows(r - 1, 1)) Then
                If Not populated Then
                    For i = first To r - 1: data(i + 8, 4) = "No text": Next
                End If
                first = r: populated = False
            End If
        Else
            first = 1
        End If
        If r > n Then Exit For
        count = doc.Lines(r, 2)
        If count > 0 Then
            data(r + 8, 1) = Mid$(doc.Text, doc.Lines(r, 1), count)
            data(r + 8, 4) = "Extracted"
            populated = True
        Else
            data(r + 8, 1) = vbNullString
            data(r + 8, 4) = "Blank"
        End If
        data(r + 8, 2) = page: data(r + 8, 3) = r - first + 1
        If (r And &HFF&) = 0 Then ReaderCheckCancel
    Next
End Sub

Private Sub PQBuildLayout(ByRef raw As Variant, ByRef spans As Variant, ByRef layoutData As Variant, ByVal n As Long, _
        ByVal dataCols As Long, ByRef plan As ReaderReport, ByRef groups As Long)
    Dim hasText As Object, mergedRows As Object, pageHeaders As Collection
    Dim bodyRanges As Collection, widths() As Double, w As Double
    Dim page As Long, priorPage As Long, outRow As Long, pageLine As Long, r As Long, c As Long
    Dim groupStart As Long, s As String, cols As Long, last As Long
    cols = dataCols
    If cols < 8 Then cols = 8
    Set hasText = CreateObject("Scripting.Dictionary")
    Set mergedRows = plan.MergedRows
    Set pageHeaders = New Collection: Set bodyRanges = New Collection
    priorPage = -1
    For r = 1 To n
        page = CLng(raw(r, 1))
        If page <= 0 Then RaiseReaderError "INVALID_RESULT", "The page number is invalid."
        If page <> priorPage Then groups = groups + 1
        priorPage = page
        If Not hasText.Exists(page) Then hasText.Add page, False
        If spans(r, 2) > 0 Then hasText(page) = True
        If (r And &HFF&) = 0 Then ReaderCheckCancel
    Next
    last = 8 + n + groups + (groups - 1) * 2
    ReaderCheckOutputSize last, cols
    ReDim layoutData(1 To last, 1 To cols)
    ReDim widths(1 To cols)
    For c = 1 To cols: widths(c) = 12#: Next
    outRow = 9: priorPage = -1
    For r = 1 To n
        page = CLng(raw(r, 1))
        If page <> priorPage Then
            If priorPage <> -1 Then
                bodyRanges.Add Array(groupStart, outRow - 1, dataCols)
                outRow = outRow + 2
            End If
            pageHeaders.Add outRow
            mergedRows.Add outRow, cols
            layoutData(outRow, 1) = "Page " & CStr(page) & " / Extraction results"
            outRow = outRow + 1: groupStart = outRow: pageLine = 0
        End If
        pageLine = pageLine + 1
        For c = 1 To dataCols
            s = raw(r, c + 1)
            If Len(s) > 0 Then
                layoutData(outRow, c) = s
                w = CDbl(Len(s)) * 1.5 + 2#
                If w > 60# Then w = 60#
                If w > widths(c) Then
                    If ReaderHasValue(s) Then widths(c) = w
                End If
            End If
        Next
        If Not CBool(hasText(page)) Then
            If pageLine = 1 Then
                For c = 1 To cols: layoutData(outRow, c) = Empty: Next
                layoutData(outRow, 1) = "No extractable text is available (for example, an image-only page)."
                mergedRows.Add outRow, cols
            End If
        End If
        priorPage = page: outRow = outRow + 1
        If (r And &HFF&) = 0 Then ReaderCheckCancel
    Next
    bodyRanges.Add Array(groupStart, outRow - 1, dataCols)
    plan.Widths = widths
    Set plan.PageHeaders = pageHeaders
    Set plan.BodyRanges = bodyRanges
End Sub
Private Sub PQAddStyleArea(ByRef batch As Range, ByVal area As Range)
    If batch Is Nothing Then
        Set batch = area
    Else
        Set batch = Application.Union(batch, area)
    End If
End Sub

Private Sub PQStylePageHeaders(ByVal headers As Range, ByVal setHeight As Boolean)
    With headers
        .Interior.Color = RGB(234, 239, 246): .Font.Bold = True
        .VerticalAlignment = xlCenter
        If setHeight Then .RowHeight = 24
    End With
End Sub

Private Sub EngineFormatLayout(ByVal ws As Worksheet, ByRef plan As ReaderReport)
    Dim bodyRanges As Collection, pageHeaders As Collection, batch As Range, allVisible As Boolean
    Dim key As Variant, row As Variant, block As Variant, i As Long, last As Long, cols As Long, area As Range
    On Error GoTo Failed
    last = plan.LastRow: cols = plan.Cols
    Set bodyRanges = plan.BodyRanges
    For i = 1 To bodyRanges.Count
        block = bodyRanges(i)
        Set area = ws.Cells(CLng(block(0)), 1).Resize(CLng(block(1)) - CLng(block(0)) + 1, CLng(block(2)))
        PQAddStyleArea batch, area
        If (i Mod 32) = 0 Or i = bodyRanges.Count Then
            With batch.Borders
                .LineStyle = xlContinuous: .Weight = xlThin: .Color = RGB(201, 210, 224)
            End With
            Set batch = Nothing
        End If
    Next i
    ReaderAutoFitVisibleRows ws.Range("A9").Resize(last - 8, cols)
    ReaderSetMinimumHeight ws, READER_OUTPUT_FIRST_ROW, last, 18#
    For Each key In plan.MergedRows.Keys
        With ws.Rows(CLng(key))
            If Not .Hidden Then
                If .RowHeight < 24 Then .RowHeight = 24
            End If
        End With
    Next
    Set pageHeaders = plan.PageHeaders
    allVisible = ReaderNoHiddenRows(ws, READER_OUTPUT_FIRST_ROW, last)
    For i = 1 To pageHeaders.Count
        row = pageHeaders(i)
        Set area = ws.Cells(CLng(row), 1).Resize(1, cols)
        If allVisible Then
            PQAddStyleArea batch, area
            If (i Mod 32) = 0 Or i = pageHeaders.Count Then
                PQStylePageHeaders batch, True
                Set batch = Nothing
            End If
        Else
            PQStylePageHeaders area, Not ws.Rows(CLng(row)).Hidden
        End If
    Next i
    Exit Sub
Failed:
    ReaderWarn "Some output formatting could not be applied: " & ws.Name & " / " & Err.Description
End Sub

Private Sub EngineVerifyLayout(ByVal ws As Worksheet, ByRef plan As ReaderReport)
    Dim first As Long, r As Long
    first = 9
    For r = 9 To plan.LastRow
        If plan.MergedRows.Exists(r) Then
            If r > first Then ReaderVerifyUnmerged ws.Cells(first, 1).Resize(r - first, plan.Cols)
            first = r + 1
        End If
    Next
    If first <= plan.LastRow Then ReaderVerifyUnmerged ws.Cells(first, 1).Resize(plan.LastRow - first + 1, plan.Cols)
End Sub

' Extraction is the only step that opens the input. A full document can be
' projected repeatedly without re-entering the engine or touching a worksheet.
Private Sub ReaderExecute(ByRef state As APP_SESSION_STATE, ByVal cleanPath As String, _
        ByVal operation As ReaderOperation, ByRef dest As OUTPUT_DESTINATION, ByVal result As Object)
    Dim doc As ReaderDocument
    doc.PdfPath = cleanPath
    ReaderCheckCancel
    EngineExtract doc
    If mSeverity >= 2 Then Exit Sub
    ReaderReturnData doc, result
    result("ReadSucceeded") = True
    ReaderCheckCancel
    If operation = READ_AND_WRITE Then
        result("WorkbookName") = dest.Book.Name
        result("SheetName") = dest.SheetName
        result("OutputMode") = CLng(dest.Mode)
        ReaderOutputDocument state, doc, dest
    End If
End Sub

Private Sub ReaderReturnData(ByRef doc As ReaderDocument, ByVal result As Object)
    result("Text") = doc.Text
    result("PageCount") = doc.PageCount
    result("RawRows") = doc.RawRows
    Set result("Tables") = doc.Tables
    Set result("TableInfo") = doc.TableInfo
    If Not doc.Regions Is Nothing Then Set result("Regions") = doc.Regions
    If Len(doc.LicenseText) > 0 Then result("LicenseText") = doc.LicenseText
End Sub

Private Sub ReaderOutputDocument(ByRef state As APP_SESSION_STATE, ByRef doc As ReaderDocument, _
        ByRef dest As OUTPUT_DESTINATION)
    Dim plan As ReaderReport, snap As Object
    ReaderSetStage "WRITE_OUTPUT"
    ReaderCreateReport doc, dest.Mode, plan
    ' The result already owns the public values. Release private buffers before backup.
    doc.Lines = Empty: doc.RawRows = Empty: doc.Text = vbNullString
    ReaderCheckCancel
    ' Recheck after the last possible yield and before creating any worksheets.
    ReaderCheckTarget dest
    Set snap = ReaderOutputSnapshot(dest.Book, dest.SheetName, dest.Role, plan.LastRow, plan.Cols)
    ReaderPreflightOutput dest.Book, snap
    EnginePublish state, dest, plan, snap, doc.LicenseText
End Sub
' Plan only the selected report. No worksheet, workbook or application calls.
Private Sub ReaderCreateReport(ByRef doc As ReaderDocument, ByVal mode As PDF_OutputMode, ByRef plan As ReaderReport)
    plan.Mode = mode
    If IsEmpty(doc.RawRows) And IsEmpty(doc.Lines) And mode <> PDF_OUTPUT_CELLS Then _
        RaiseReaderError "NO_PAGE_DATA", "No page-level text data is available for worksheet output."
    Select Case mode
        Case PDF_OUTPUT_LAYOUT
            Set plan.MergedRows = CreateObject("Scripting.Dictionary")
            EnginePlanLayout doc, plan
        Case PDF_OUTPUT_ROWS
            EnginePlanRows doc, plan.Data
        Case PDF_OUTPUT_CELLS
            EnginePlanCells doc, plan.Data
        Case Else
            RaiseReaderError "INVALID_OPTION", "The output mode is invalid."
    End Select
    plan.LastRow = UBound(plan.Data, 1): plan.Cols = UBound(plan.Data, 2)
    ReaderCheckOutputSize plan.LastRow, plan.Cols
    ReaderHeadings doc, plan.Data, mode
    ' Escape all strings once, in the report rather than the extracted document.
    ReaderProtectOutputValues plan.Data
End Sub

Private Sub ReaderHeadings(ByRef doc As ReaderDocument, ByRef data As Variant, ByVal mode As PDF_OutputMode)
    data(4, 1) = Mid$(doc.PdfPath, InStrRev(doc.PdfPath, "\") + 1)
    If mode = PDF_OUTPUT_LAYOUT Then
        data(2, 1) = "PDF Text and Table Layout " & MODULE_VERSION
        data(8, 1) = "Extraction results"
    Else
        ReaderFlatHeaders data, mode
    End If
    If IsEmpty(data(5, 1)) Then data(5, 1) = CStr(doc.PageCount) & " page(s) / " & Format$(UBound(data, 1) - 8, "#,##0") & "Row"
End Sub
Private Function ReaderQuoteCell(ByRef s As String, Optional ByVal snapshot As Boolean = False) As String
    Dim limit As Long
    If Len(s) = 0 Then Exit Function
    If snapshot Then limit = MAX_SNAPSHOT_CHARS Else limit = EXCEL_MAX_CELL_CHARS
    If Len(s) > limit Then
        RaiseReaderError "CELL_TEXT_TOO_LONG", "Text to be written exceeds the worksheet cell limit. Text will not be truncated."
    End If
    ReaderQuoteCell = "'" & s
End Function

Private Sub ReaderProtectOutputValues(ByRef values As Variant, Optional ByVal snapshot As Boolean = False)
    Dim r As Long, c As Long
    Dim last As Long
    last = UBound(values, 1)
    For r = 1 To last
        If (r And &H3FF&) = 0 Then ReaderCheckCancel
        For c = 1 To UBound(values, 2)
            If VarType(values(r, c)) = vbString Then values(r, c) = ReaderQuoteCell(CStr(values(r, c)), snapshot)
        Next
    Next
End Sub

Private Sub ReaderAssertNoOutputFormula(ByVal area As Range)
    Dim flag As Variant
    flag = area.HasFormula
    If IsNull(flag) Then RaiseReaderError "OUTPUT_VERIFY_FAILED", "An output value was converted to a formula."
    If CBool(flag) Then RaiseReaderError "OUTPUT_VERIFY_FAILED", "An output value was converted to a formula."
End Sub
' Output owns the A1-based rectangle recorded by the PQP1 tag, including headings.
' Snapshots keep prior values, number formats, merges, dimensions and ownership. Formulas are backed up as values.
Private Function ReaderValidateTarget( _
    ByRef dest As OUTPUT_DESTINATION, _
    ByRef outCode As String, ByRef outMsg As String) As Boolean

    Dim wb As Workbook, ws As Worksheet, last As Long, cols As Long
    Dim number As Long, source As String, description As String
    On Error GoTo Failed
    outCode = "": outMsg = ""
    Set wb = dest.Book
    If Not WorkbookIsOpen(wb) Then RaiseReaderError "INVALID_WORKBOOK", "The output workbook is no longer open."
    If wb.IsAddin Then RaiseReaderError "INVALID_WORKBOOK", "Import this module into a standard macro-enabled workbook."
    If wb.MultiUserEditing Then RaiseReaderError "INVALID_WORKBOOK", "This operation is unavailable while legacy shared-workbook change tracking is enabled."
    If wb.ProtectStructure Then RaiseReaderError "WORKBOOK_PROTECTED", "The workbook structure is protected. Remove the protection before trying again."
    Set ws = ReaderFindWorksheet(wb, dest.SheetName)
    If Not ws Is Nothing Then
        If dest.Numbered Then RaiseReaderError "SHEET_CONFLICT", "A numbered sheet name was taken. Please retry."
        ReaderReadOutputExtent ws, dest.Role, last, cols
        If ws.ProtectContents Or ws.ProtectDrawingObjects Or ws.ProtectScenarios Then RaiseReaderError "SHEET_PROTECTED", "Unprotect the output sheet: " & ws.Name
        dest.SheetName = ws.Name
    End If
    If Not dest.ShowSheet Then
        If Not ReaderHasOtherVisibleSheet(wb, dest.SheetName) Then RaiseReaderError "NO_VISIBLE_SHEET", "Another visible sheet is required to hide the output."
    End If
    ReaderValidateTarget = True
    Exit Function
Failed:
    number = Err.Number: source = Err.Source: description = Err.Description
    outCode = ReaderOutputErrorCode(number, source): outMsg = description
    ReaderRecordFailure outCode, outMsg, "OUTPUT_PREFLIGHT", number, source, description
End Function
Private Sub ReaderCheckOutputSize(ByVal last As Long, ByVal cols As Long)
    If last < 9 Or last > READER_OUTPUT_MAX_ROWS Or cols < 1 Or cols > READER_OUTPUT_MAX_COLS Then RaiseReaderError "OUTPUT_LIMIT", "Worksheet output exceeds the limit of 100,000 rows or 120 columns."
    If CDbl(last) * CDbl(cols) > READER_OUTPUT_MAX_CELLS Then RaiseReaderError "OUTPUT_LIMIT", "Worksheet output exceeds the limit of 2,000,000 cells."
End Sub

Private Function ReaderGetOutputTag(ByVal ws As Worksheet) As String
    Dim prop As Object, count As Long
    For Each prop In ws.CustomProperties
        If StrComp(prop.Name, READER_OUTPUT_PROPERTY, vbTextCompare) = 0 Then
            count = count + 1: ReaderGetOutputTag = CStr(prop.Value)
        End If
    Next
    If count > 1 Then RaiseReaderError "OUTPUT_METADATA_ERROR", "Duplicate sheet ownership metadata: " & ws.Name
End Function

Private Sub ReaderSetOutputTag(ByVal ws As Worksheet, ByVal value As String)
    Dim prop As Object, found As Boolean
    For Each prop In ws.CustomProperties
        If StrComp(prop.Name, READER_OUTPUT_PROPERTY, vbTextCompare) = 0 Then
            If found Then RaiseReaderError "OUTPUT_METADATA_ERROR", "Duplicate sheet ownership metadata."
            prop.Value = value: found = True
        End If
    Next
    If Not found Then ws.CustomProperties.Add Name:=READER_OUTPUT_PROPERTY, Value:=value
    If StrComp(ReaderGetOutputTag(ws), value, vbBinaryCompare) <> 0 Then RaiseReaderError "OUTPUT_METADATA_ERROR", "Could not verify sheet ownership metadata."
End Sub

Private Function ReaderReadOutputExtent(ByVal ws As Worksheet, ByVal role As String, ByRef last As Long, ByRef cols As Long) As String
    Dim value As String, pieces As Variant
    value = ReaderGetOutputTag(ws)
    pieces = Split(value, "|")
    If UBound(pieces) <> 3 Then RaiseReaderError "SHEET_CONFLICT", "A sheet with the same name already exists. Its ownership by this PQ reader cannot be verified, so it will not be modified: " & ws.Name
    If pieces(0) <> READER_OUTPUT_TAG Or pieces(1) <> role Then RaiseReaderError "SHEET_CONFLICT", "A sheet with the same name is used for another purpose. The update was stopped without modifying it: " & ws.Name
    last = ReaderOutputUInt(CStr(pieces(2))): cols = ReaderOutputUInt(CStr(pieces(3)))
    If last <> 8 Then ReaderCheckOutputSize last, cols
    If (role = "ROWS" And cols <> 4) Or (role = "CELLS" And cols <> 5) Or (role = "LAYOUT" And cols < 8) Then _
        RaiseReaderError "OUTPUT_METADATA_ERROR", "Could not verify the column count metadata."
    If cols > READER_OUTPUT_MAX_COLS Then RaiseReaderError "OUTPUT_METADATA_ERROR", "Could not verify the column count metadata."
    ReaderReadOutputExtent = value
End Function

Private Function ReaderOutputUInt(ByVal value As String) As Long
    Dim i As Long, ch As Long
    If Len(value) = 0 Or Len(value) > 6 Then RaiseReaderError "OUTPUT_METADATA_ERROR", "The sheet management number is invalid."
    For i = 1 To Len(value)
        ch = AscW(Mid$(value, i, 1))
        If ch < 48 Or ch > 57 Then RaiseReaderError "OUTPUT_METADATA_ERROR", "The sheet management number is invalid."
    Next
    ReaderOutputUInt = CLng(value)
End Function

Private Function ReaderOutputErrorCode(ByVal number As Long, ByVal source As String) As String
    If number = 18 Then
        ReaderOutputErrorCode = "CANCELLED"
    ElseIf Left$(source, Len(MODULE_NAME) + 1) = MODULE_NAME & "." Then
        ReaderOutputErrorCode = Mid$(source, Len(MODULE_NAME) + 2)
    Else
        ReaderOutputErrorCode = "SHEET_UPDATE_ERROR"
    End If
End Function
Private Function ReaderOutputSnapshot( _
    ByVal wb As Workbook, ByVal name As String, ByVal role As String, _
    ByVal newLast As Long, ByVal newCols As Long) As Object

    Dim snap As Object, ws As Worksheet, last As Long, cols As Long
    Set snap = CreateObject("Scripting.Dictionary")
    Set ws = ReaderFindWorksheet(wb, name)
    Set snap("Sheet") = ws
    snap("Name") = name: snap("Role") = role
    snap("NewLast") = newLast: snap("NewCols") = newCols
    snap("Changed") = False: snap("Created") = False
    snap("OldLast") = 0&: snap("OldCols") = 0&
    snap("OldTag") = ""
    If Not ws Is Nothing Then
        snap("OldTag") = ReaderReadOutputExtent(ws, role, last, cols)
        snap("OldLast") = last: snap("OldCols") = cols
    End If
    Set ReaderOutputSnapshot = snap
End Function

Private Sub ReaderPreflightOutput(ByVal wb As Workbook, ByVal snap As Object)
    Dim ws As Worksheet, oldLast As Long, oldCols As Long, newLast As Long, newCols As Long
    Dim area As Range, owned As Range, obj As Object, limitSheet As Worksheet
    oldLast = CLng(snap("OldLast")): oldCols = CLng(snap("OldCols"))
    newLast = CLng(snap("NewLast")): newCols = CLng(snap("NewCols"))
    ReaderCheckOutputSize newLast, newCols
    If wb.Worksheets.Count > 0 Then
        Set limitSheet = wb.Worksheets(1)
        If newLast > limitSheet.Rows.Count Or newCols > limitSheet.Columns.Count Then RaiseReaderError "OUTPUT_LIMIT", "The row or column limit of this workbook format has been exceeded."
    ElseIf wb.FileFormat = xlExcel8 Or wb.FileFormat = xlExcel9795 Or wb.FileFormat = xlExcel5 Then
        If newLast > 65536 Or newCols > 256 Then RaiseReaderError "OUTPUT_LIMIT", "The row or column limit of this workbook format has been exceeded."
    End If
    Set ws = snap("Sheet")
    If ws Is Nothing Then Exit Sub
    If newLast > ws.Rows.Count Or newCols > ws.Columns.Count Or oldLast > ws.Rows.Count Or oldCols > ws.Columns.Count Then RaiseReaderError "OUTPUT_LIMIT", "The row or column limit of this workbook format has been exceeded."
    For Each area In ReaderRangeDifference(ws, newLast, newCols, oldLast, oldCols)
        If Application.WorksheetFunction.CountA(area) <> 0 Then RaiseReaderError "OUTPUT_RANGE_CONFLICT", "The output expansion area contains values or formulas. Existing data was left unchanged: " & ws.Name
    Next
    Set owned = Application.Union(ws.Range("A1").Resize(oldLast, oldCols), ws.Range("A1").Resize(newLast, newCols))
    For Each obj In ws.ListObjects
        If Not Application.Intersect(obj.Range, owned) Is Nothing Then RaiseReaderError "SHEET_CONFLICT", "The managed output area contains an Excel table: " & ws.Name
    Next
    For Each obj In ws.PivotTables
        If Not Application.Intersect(obj.TableRange2, owned) Is Nothing Then RaiseReaderError "SHEET_CONFLICT", "The managed output area contains a PivotTable: " & ws.Name
    Next
    ReaderCheckOutputBoundary ws, oldLast, oldCols, newLast, newCols
End Sub

Private Function ReaderRangeDifference( _
    ByVal ws As Worksheet, ByVal outerLast As Long, ByVal outerCols As Long, _
    ByVal innerLast As Long, ByVal innerCols As Long) As Collection

    Dim areas As New Collection, topLast As Long
    If outerLast > innerLast Then areas.Add ws.Cells(innerLast + 1, 1).Resize(outerLast - innerLast, outerCols)
    topLast = outerLast
    If innerLast < topLast Then topLast = innerLast
    If outerCols > innerCols And topLast > 0 Then areas.Add ws.Cells(1, innerCols + 1).Resize(topLast, outerCols - innerCols)
    Set ReaderRangeDifference = areas
End Function

Private Sub ReaderCheckOutputBoundary( _
    ByVal ws As Worksheet, ByVal oldLast As Long, ByVal oldCols As Long, _
    ByVal newLast As Long, ByVal newCols As Long)

    Dim edges As New Collection, edge As Range, cell As Range, merged As Range, flag As Variant
    Dim bottom As Long, right As Long
    edges.Add ws.Cells(oldLast, 1).Resize(1, oldCols)
    edges.Add ws.Cells(1, oldCols).Resize(oldLast, 1)
    edges.Add ws.Cells(newLast, 1).Resize(1, newCols)
    edges.Add ws.Cells(1, newCols).Resize(newLast, 1)
    For Each edge In edges
        flag = edge.MergeCells
        If IsNull(flag) Then flag = True
        If CBool(flag) Then
            For Each cell In edge.Cells
                Set merged = cell.MergeArea
                bottom = merged.Row + merged.Rows.Count - 1
                right = merged.Column + merged.Columns.Count - 1
                If Not ((bottom <= oldLast And right <= oldCols) Or (bottom <= newLast And right <= newCols)) Then
                    RaiseReaderError "OUTPUT_RANGE_CONFLICT", "Merged cells extend outside the managed output area. Existing data was left unchanged: " & ws.Name
                End If
            Next
        End If
    Next
End Sub
Private Function ReaderNoHiddenRows(ByVal ws As Worksheet, ByVal firstRow As Long, ByVal lastRow As Long) As Boolean
    Dim visible As Range, rowCount As Long
    On Error GoTo Ambiguous
    If lastRow < firstRow Then ReaderNoHiddenRows = True: Exit Function
    If firstRow = lastRow Then ReaderNoHiddenRows = Not ws.Rows(firstRow).Hidden: Exit Function
    rowCount = lastRow - firstRow + 1
    ' A hidden column A or an indeterminate selection falls back to individual rows.
    Set visible = ws.Cells(firstRow, 1).Resize(rowCount, 1).SpecialCells(xlCellTypeVisible)
    If Not visible Is Nothing Then ReaderNoHiddenRows = (visible.CountLarge = rowCount)
    Exit Function
Ambiguous:
    If Err.Number = 18 Then Err.Raise Err.Number, Err.Source, Err.Description
End Function

Private Function ReaderUniformRowHeight(ByVal rowRange As Range, ByRef height As Double) As Boolean
    Dim value As Variant, standard As Variant
    On Error GoTo Ambiguous
    ' RowHeight alone may report the first row of a mixed-height range.
    value = rowRange.RowHeight
    If IsNull(value) Or IsEmpty(value) Then Exit Function
    standard = rowRange.UseStandardHeight
    If VarType(standard) <> vbBoolean Then Exit Function
    height = CDbl(value)
    ReaderUniformRowHeight = True
    Exit Function
Ambiguous:
    If Err.Number = 18 Then Err.Raise Err.Number, Err.Source, Err.Description
End Function

Private Sub ReaderApplyRowHeights(ByVal target As Worksheet, ByVal firstRow As Long, ByVal lastRow As Long, _
                              ByVal fixedHeight As Double)
    Dim r As Long, runStart As Long, height As Double, runHeight As Double
    Dim allVisible As Boolean
    If lastRow < firstRow Then Exit Sub
    allVisible = ReaderNoHiddenRows(target, firstRow, lastRow)
    height = fixedHeight
    If allVisible Then
        target.Rows(firstRow).Resize(lastRow - firstRow + 1).RowHeight = height
        Exit Sub
    End If
    For r = firstRow To lastRow + 1
        If r > lastRow Then
            height = -1#
        Else
            height = fixedHeight
            If Not allVisible Then
                If target.Rows(r).Hidden Then height = -1#
            End If
        End If
        If runStart > 0 Then
            If height <> runHeight Then
                target.Rows(runStart).Resize(r - runStart).RowHeight = runHeight
                runStart = 0
            End If
        End If
        If height >= 0# And runStart = 0 Then runStart = r: runHeight = height
        If ((r - firstRow) And &HFFF&) = 0 Then ReaderCheckCancel
    Next
End Sub

Private Sub ReaderAutoFitVisibleRows(ByVal area As Range)
    Dim ws As Worksheet, n As Long, r As Long, runStart As Long, visible As Boolean
    Set ws = area.Worksheet: n = area.Rows.Count
    If ReaderNoHiddenRows(ws, area.Row, area.Row + n - 1) Then
        area.Rows.AutoFit
        Exit Sub
    End If
    For r = 1 To n + 1
        visible = False
        If r <= n Then visible = Not ws.Rows(area.Row + r - 1).Hidden
        If visible Then
            If runStart = 0 Then runStart = r
        ElseIf runStart > 0 Then
            area.Rows(runStart).Resize(r - runStart).Rows.AutoFit
            runStart = 0
        End If
        If (r And &HFFF&) = 0 Then ReaderCheckCancel
    Next
End Sub

Private Sub ReaderSetMinimumHeight(ByVal ws As Worksheet, ByVal firstRow As Long, ByVal lastRow As Long, ByVal minimum As Double)
    Dim r As Long, runStart As Long, height As Double, allVisible As Boolean, raiseRow As Boolean
    Dim first As Long, last As Long, rows As Range, uniform As Boolean
    If lastRow < firstRow Then Exit Sub
    allVisible = ReaderNoHiddenRows(ws, firstRow, lastRow)
    If allVisible Then
        Set rows = ws.Rows(firstRow).Resize(lastRow - firstRow + 1)
        If ReaderUniformRowHeight(rows, height) Then
            If height < minimum Then rows.RowHeight = minimum
            Exit Sub
        End If
    End If
    For first = firstRow To lastRow Step 64
        last = first + 63
        If last > lastRow Then last = lastRow
        uniform = False
        If allVisible Then
            Set rows = ws.Rows(first).Resize(last - first + 1)
            uniform = ReaderUniformRowHeight(rows, height)
        End If
        If uniform Then
            If height < minimum Then rows.RowHeight = minimum
        Else
            For r = first To last + 1
                raiseRow = False
                If r <= last Then
                    If ws.Rows(r).RowHeight < minimum Then
                        raiseRow = True
                        If Not allVisible Then raiseRow = Not ws.Rows(r).Hidden
                    End If
                End If
                If raiseRow Then
                    If runStart = 0 Then runStart = r
                ElseIf runStart > 0 Then
                    ws.Rows(runStart).Resize(r - runStart).RowHeight = minimum
                    runStart = 0
                End If
            Next r
        End If
        If ((first - firstRow) And &HFFF&) = 0 Then ReaderCheckCancel
    Next first
End Sub

Private Function ReaderCaptureRowHeights(ByVal ws As Worksheet, ByVal firstRow As Long, ByVal lastRow As Long) As Variant
    Dim heights() As Double, r As Long, first As Long, last As Long, height As Double
    Dim allVisible As Boolean, uniform As Boolean
    ReDim heights(firstRow To lastRow)
    allVisible = ReaderNoHiddenRows(ws, firstRow, lastRow)
    For first = firstRow To lastRow Step 64
        last = first + 63
        If last > lastRow Then last = lastRow
        uniform = False
        If allVisible Then uniform = ReaderUniformRowHeight(ws.Rows(first).Resize(last - first + 1), height)
        For r = first To last
            If uniform Then
                heights(r) = height
            ElseIf allVisible Then
                heights(r) = ws.Rows(r).RowHeight
            ElseIf ws.Rows(r).Hidden Then
                heights(r) = -1#
            Else
                heights(r) = ws.Rows(r).RowHeight
            End If
        Next r
        If ((first - firstRow) And &HFFF&) = 0 Then ReaderCheckCancel
    Next first
    ReaderCaptureRowHeights = heights
End Function

Private Sub ReaderCaptureDimensions(ByVal ws As Worksheet, ByVal snap As Object)
    Dim last As Long, cols As Long, c As Long, height As Double, widths() As Double
    last = CLng(snap("NewLast")): cols = CLng(snap("NewCols"))
    If CLng(snap("OldLast")) > last Then last = CLng(snap("OldLast"))
    If CLng(snap("OldCols")) > cols Then cols = CLng(snap("OldCols"))
    snap("DimensionLast") = last
    ' Header heights vary even when the entire body has one height.
    snap("HeaderHeights") = ReaderCaptureRowHeights(ws, 1, READER_OUTPUT_FIRST_ROW - 1)
    snap("UniformHeight") = -1#
    If ReaderNoHiddenRows(ws, READER_OUTPUT_FIRST_ROW, last) Then
        If ReaderUniformRowHeight(ws.Rows(READER_OUTPUT_FIRST_ROW).Resize(last - READER_OUTPUT_FIRST_ROW + 1), height) Then _
            snap("UniformHeight") = height
    End If
    If CDbl(snap("UniformHeight")) < 0# Then _
        snap("Heights") = ReaderCaptureRowHeights(ws, READER_OUTPUT_FIRST_ROW, last)
    ReDim widths(1 To cols)
    For c = 1 To cols
        If ws.Columns(c).Hidden Then widths(c) = -1# Else widths(c) = ws.Columns(c).ColumnWidth
    Next
    snap("ColumnWidths") = widths
End Sub

Private Sub ReaderRestoreRowHeights(ByVal ws As Worksheet, ByRef heights As Variant, Optional ByVal tolerance As Double = 0.01)
    Dim r As Long, runStart As Long, height As Double, runHeight As Double
    For r = LBound(heights) To UBound(heights) + 1
        height = -1#
        If r <= UBound(heights) Then
            height = CDbl(heights(r))
            If CBool(ws.Rows(r).Hidden) <> (height < 0#) Then ws.Rows(r).Hidden = (height < 0#)
        End If
        If runStart > 0 Then
            If height <> runHeight Then
                ws.Rows(runStart).Resize(r - runStart).RowHeight = runHeight
                runStart = 0
            End If
        End If
        If height >= 0# And runStart = 0 Then runStart = r: runHeight = height
    Next
    For r = LBound(heights) To UBound(heights)
        height = CDbl(heights(r))
        If CBool(ws.Rows(r).Hidden) <> (height < 0#) Then GoTo Mismatch
        If height >= 0# Then
            If Abs(CDbl(ws.Rows(r).RowHeight) - height) > tolerance Then GoTo Mismatch
        End If
    Next
    Exit Sub
Mismatch:
    RaiseReaderError "OUTPUT_ROLLBACK_FAILED", "Restoring the output values could not be confirmed: " & ws.Name
End Sub

Private Sub ReaderRestoreDimensions(ByVal ws As Worksheet, ByVal snap As Object)
    Dim last As Long, r As Long, c As Long, height As Double, actual As Double, width As Double
    Dim widths As Variant, heights As Variant, body As Range
    last = CLng(snap("DimensionLast")): height = CDbl(snap("UniformHeight"))
    ' Changing a column width can affect wrapped rows. Restore row heights last.
    widths = snap("ColumnWidths")
    For c = 1 To UBound(widths)
        width = CDbl(widths(c))
        With ws.Columns(c)
            If CBool(.Hidden) <> (width < 0#) Then .Hidden = (width < 0#)
            If width >= 0# Then .ColumnWidth = width
            If CBool(.Hidden) <> (width < 0#) Then GoTo Mismatch
            If width >= 0# Then
                If Abs(CDbl(.ColumnWidth) - width) > 0.001 Then GoTo Mismatch
            End If
        End With
    Next
    heights = snap("HeaderHeights")
    ReaderRestoreRowHeights ws, heights
    If height < 0# Then
        heights = snap("Heights")
        ReaderRestoreRowHeights ws, heights
    Else
        Set body = ws.Rows(READER_OUTPUT_FIRST_ROW).Resize(last - READER_OUTPUT_FIRST_ROW + 1)
        ' A uniform snapshot was recorded only when *all* these rows were visible.
        If Not ReaderNoHiddenRows(ws, READER_OUTPUT_FIRST_ROW, last) Then
            For r = READER_OUTPUT_FIRST_ROW To last
                If ws.Rows(r).Hidden Then ws.Rows(r).Hidden = False
            Next
        End If
        ReaderApplyRowHeights ws, READER_OUTPUT_FIRST_ROW, last, height
        If ReaderNoHiddenRows(ws, READER_OUTPUT_FIRST_ROW, last) And ReaderUniformRowHeight(body, actual) Then
            If Abs(actual - height) > 0.01 Then GoTo Mismatch
        Else
            For r = READER_OUTPUT_FIRST_ROW To last
                If ws.Rows(r).Hidden Then GoTo Mismatch
                If Abs(CDbl(ws.Rows(r).RowHeight) - height) > 0.01 Then GoTo Mismatch
            Next
        End If
    End If
    Exit Sub
Mismatch:
    RaiseReaderError "OUTPUT_ROLLBACK_FAILED", "Restoring the output values could not be confirmed: " & ws.Name
End Sub
Private Sub ReaderSnapshotArea(ByVal area As Range, ByVal dest As Worksheet, ByVal splitAtMerges As Boolean, ByVal plainCopy As Boolean)
    Dim saved As Range, merged As Range, flag As Variant
    Dim nr As Long, nc As Long, half As Long
    If splitAtMerges Then
        ' A merge can cross the join between the two rectangles of an L-shaped snapshot.
        ' Split mixed blocks, and copy each such merge once from its original top-left cell.
        flag = area.MergeCells
        If IsNull(flag) Then flag = True
        If CBool(flag) Then
            nr = area.Rows.Count: nc = area.Columns.Count
            Set merged = area.Cells(1, 1).MergeArea
            If merged.Row + merged.Rows.Count >= area.Row + nr And _
               merged.Column + merged.Columns.Count >= area.Column + nc Then
                If merged.Row <> area.Row Or merged.Column <> area.Column Then Exit Sub
                Set area = merged
            ElseIf nr > 1 Then
                half = nr \ 2
                ReaderSnapshotArea area.Resize(half, nc), dest, True, plainCopy
                ReaderSnapshotArea area.Rows(half + 1).Resize(nr - half, nc), dest, True, plainCopy
                Exit Sub
            Else
                half = nc \ 2
                ReaderSnapshotArea area.Resize(1, half), dest, True, plainCopy
                ReaderSnapshotArea area.Columns(half + 1).Resize(1, nc - half), dest, True, plainCopy
                Exit Sub
            End If
        End If
    End If
    Set saved = dest.Range(area.Address)
    If plainCopy Then
        flag = area.HasFormula
        If Not IsNull(flag) Then
            If Not CBool(flag) Then
                area.Copy Destination:=saved
                Exit Sub
            End If
        End If
    End If
    ReaderSnapshotValueFormats area, saved
End Sub

Private Sub ReaderReadBlockValues(ByVal area As Range, ByRef data As Variant)
    Dim nr As Long, nc As Long, r As Long, c As Long, scalar As Variant
    data = area.Value2
    If IsArray(data) Then Exit Sub
    nr = area.Rows.Count: nc = area.Columns.Count
    scalar = data
    ReDim data(1 To nr, 1 To nc)
    If nr = 1 And nc = 1 Then
        data(1, 1) = scalar
    Else
        For r = 1 To nr
            For c = 1 To nc
                data(r, c) = area.Cells(r, c).Value2
            Next c
        Next r
    End If
End Sub

Private Sub ReaderSnapshotValueFormats(ByVal source As Range, ByVal target As Range)
    Dim data As Variant, number As Long, description As String, origin As String
    ' Preserve the accepted value-only policy for legacy formulas; never copy shapes.
    ReaderReadBlockValues source, data
    ReaderProtectOutputValues data, True
    target.NumberFormat = "@"
    target.Value2 = data
    ReaderMirrorSnapshotMerges source, target.Worksheet
    On Error GoTo CopyFailed
    source.Copy
    target.PasteSpecial Paste:=xlPasteFormats
    Application.CutCopyMode = False
    Exit Sub
CopyFailed:
    number = Err.Number: origin = Err.Source: description = Err.Description
    On Error Resume Next
    Application.CutCopyMode = False
    On Error GoTo 0
    Err.Raise number, origin, description
End Sub

Private Sub ReaderMirrorSnapshotMerges(ByVal area As Range, ByVal dest As Worksheet)
    Dim flag As Variant, merged As Range, first As Range
    Dim nr As Long, nc As Long, half As Long
    flag = area.MergeCells
    If Not IsNull(flag) Then
        If Not CBool(flag) Then Exit Sub
    End If
    Set merged = area.Cells(1, 1).MergeArea
    nr = area.Rows.Count: nc = area.Columns.Count
    If merged.Row + merged.Rows.Count >= area.Row + nr And _
       merged.Column + merged.Columns.Count >= area.Column + nc Then
        If merged.Row = area.Row And merged.Column = area.Column Then
            Set first = dest.Cells(merged.Row, merged.Column)
            If first.MergeArea.Address <> merged.Address Then dest.Range(merged.Address).Merge
        End If
    ElseIf nr > 1 Then
        half = nr \ 2
        ReaderMirrorSnapshotMerges area.Resize(half, nc), dest
        ReaderMirrorSnapshotMerges area.Rows(half + 1).Resize(nr - half, nc), dest
    Else
        half = nc \ 2
        ReaderMirrorSnapshotMerges area.Resize(1, half), dest
        ReaderMirrorSnapshotMerges area.Columns(half + 1).Resize(1, nc - half), dest
    End If
End Sub

Private Function ReaderSameCellValue(ByVal a As Variant, ByVal b As Variant) As Boolean
    If IsEmpty(a) Or IsEmpty(b) Then
        If IsError(a) Or IsError(b) Or IsNull(a) Or IsNull(b) Then Exit Function
        ReaderSameCellValue = (Len(CStr(a)) = 0 And Len(CStr(b)) = 0)
    ElseIf IsError(a) Or IsError(b) Then
        If IsError(a) And IsError(b) Then ReaderSameCellValue = (CStr(a) = CStr(b))
    ElseIf IsNull(a) Or IsNull(b) Then
        ReaderSameCellValue = IsNull(a) And IsNull(b)
    ElseIf VarType(a) = vbString Or VarType(b) = vbString Then
        If VarType(a) = vbString And VarType(b) = vbString Then
            ReaderSameCellValue = (StrComp(CStr(a), CStr(b), vbBinaryCompare) = 0)
        End If
    Else
        ReaderSameCellValue = (a = b)
    End If
End Function
Private Sub ReaderVerifyUnmerged(ByVal area As Range)
    Dim flag As Variant, row As Range
    flag = area.MergeCells
    If IsNull(flag) Then
        For Each row In area.Rows
            flag = row.MergeCells
            If IsNull(flag) Then RaiseReaderError "OUTPUT_VERIFY_FAILED", "An unexpected merged cell was detected."
            If CBool(flag) Then RaiseReaderError "OUTPUT_VERIFY_FAILED", "An unexpected merged cell was detected."
        Next row
    ElseIf CBool(flag) Then
        RaiseReaderError "OUTPUT_VERIFY_FAILED", "An unexpected merged cell was detected."
    End If
End Sub

Private Sub ReaderVerifyCopiedArea(ByVal source As Range, ByVal target As Range, Optional ByVal valuesOnly As Boolean = False)
    Dim a As Variant, b As Variant, va As Variant, vb As Variant
    Dim first As Long, count As Long, rowsN As Long, cols As Long, r As Long, c As Long
    Dim sourceCell As Range, targetCell As Range, sourceChunk As Range, targetChunk As Range
    Dim checkFormulas As Boolean, skipMerge As Boolean, rowHasMerge As Boolean

    rowsN = source.Rows.Count: cols = source.Columns.Count
    If rowsN <> target.Rows.Count Or cols <> target.Columns.Count Then
        RaiseReaderError "OUTPUT_VERIFY_FAILED", "Could not verify the backed-up or restored cell values."
    End If
    If valuesOnly Then
        ReaderAssertNoOutputFormula target
    Else
        va = source.HasFormula: vb = target.HasFormula
        If IsNull(va) Xor IsNull(vb) Then RaiseReaderError "OUTPUT_VERIFY_FAILED", "Could not verify the presence or absence of formulas in the backup or restored cells."
        If IsNull(va) Then
            checkFormulas = True
        Else
            If CBool(va) <> CBool(vb) Then RaiseReaderError "OUTPUT_VERIFY_FAILED", "Could not verify the presence or absence of formulas in the backup or restored cells."
            checkFormulas = CBool(va)
        End If
    End If
    For first = 1 To rowsN Step 1024
        count = rowsN - first + 1
        If count > 1024 Then count = 1024
        Set sourceChunk = source.Cells(first, 1).Resize(count, cols)
        Set targetChunk = target.Cells(first, 1).Resize(count, cols)
        ReaderReadBlockValues sourceChunk, a
        ReaderReadBlockValues targetChunk, b
        For r = 1 To count
            For c = 1 To cols
                If valuesOnly And VarType(a(r, c)) = vbString Then
                    If Len(a(r, c)) > MAX_SNAPSHOT_CHARS Then _
                        RaiseReaderError "CELL_TEXT_TOO_LONG", "Text to be written exceeds the worksheet cell limit. Text will not be truncated."
                End If
                If Not ReaderSameCellValue(a(r, c), b(r, c)) Then RaiseReaderError "OUTPUT_VERIFY_FAILED", "Could not verify the backed-up or restored cell values."
                If checkFormulas Then
                    Set sourceCell = sourceChunk.Cells(r, c): Set targetCell = targetChunk.Cells(r, c)
                    va = sourceCell.HasFormula: vb = targetCell.HasFormula
                    If CBool(va) <> CBool(vb) Then RaiseReaderError "OUTPUT_VERIFY_FAILED", "Could not verify the presence or absence of formulas in the backup or restored cells."
                    If CBool(va) Then
                        If Not ReaderSameCellValue(sourceCell.Formula, targetCell.Formula) Then RaiseReaderError "OUTPUT_VERIFY_FAILED", "Could not verify the backed-up or restored formulas."
                    End If
                End If
            Next c
        Next r
    Next first

    va = source.MergeCells: vb = target.MergeCells
    If Not IsNull(va) And Not IsNull(vb) Then skipMerge = Not CBool(va) And Not CBool(vb)
    If Not skipMerge Then
        For r = 1 To rowsN
            va = source.Rows(r).MergeCells: vb = target.Rows(r).MergeCells
            rowHasMerge = True
            If Not IsNull(va) And Not IsNull(vb) Then rowHasMerge = CBool(va) Or CBool(vb)
            If rowHasMerge Then
                c = 1
                Do While c <= cols
                    Set sourceCell = source.Cells(r, c).MergeArea
                    Set targetCell = target.Cells(r, c).MergeArea
                    If sourceCell.Address <> targetCell.Address Then RaiseReaderError "OUTPUT_VERIFY_FAILED", "Could not verify the backed-up or restored merged areas."
                    c = sourceCell.Column + sourceCell.Columns.Count - source.Column + 1
                Loop
            End If
        Next r
    End If

    ReaderVerifyNumberFormats source, target
End Sub

Private Sub ReaderVerifyNumberFormats(ByVal source As Range, ByVal target As Range)
    Dim va As Variant, vb As Variant, r As Long, c As Long, n As Long, half As Long
    va = source.NumberFormat: vb = target.NumberFormat
    If Not IsNull(va) And Not IsNull(vb) Then
        If CStr(va) <> CStr(vb) Then GoTo Mismatch
        Exit Sub
    End If
    If source.Columns.Count > 1 Then
        For c = 1 To source.Columns.Count
            ReaderVerifyNumberFormats source.Columns(c), target.Columns(c)
        Next c
    Else
        n = source.Rows.Count
        If n > 32 Then
            ' Text sheet columns B and C have a small text header and a long numeric body.
            half = n \ 2
            ReaderVerifyNumberFormats source.Resize(half, 1), target.Resize(half, 1)
            ReaderVerifyNumberFormats source.Rows(half + 1).Resize(n - half, 1), target.Rows(half + 1).Resize(n - half, 1)
        Else
            For r = 1 To n
                va = source.Cells(r, 1).NumberFormat: vb = target.Cells(r, 1).NumberFormat
                If IsNull(va) Or IsNull(vb) Then GoTo Mismatch
                If CStr(va) <> CStr(vb) Then GoTo Mismatch
            Next r
        End If
    End If
    Exit Sub
Mismatch:
    RaiseReaderError "OUTPUT_VERIFY_FAILED", "Could not verify the backed-up or restored number formats."
End Sub
Private Function ReaderRestoreOutput(ByVal snap As Object, ByVal wb As Workbook) As Boolean
    Dim ws As Worksheet, saved As Worksheet, area As Range, sh As Object
    Dim oldLast As Long, oldCols As Long, newLast As Long, newCols As Long
    Dim number As Long, source As String, description As String, deletedName As String
    On Error GoTo Failed
    Set ws = snap("Sheet")
    If Not ws.Parent Is wb Then RaiseReaderError "OUTPUT_ROLLBACK_FAILED", "Recovery will not modify a sheet in another workbook."
    If CBool(snap("Created")) Then
        deletedName = ws.Name
        ws.Delete
        For Each sh In wb.Sheets
            If StrComp(CStr(sh.Name), deletedName, vbBinaryCompare) = 0 Then RaiseReaderError "OUTPUT_ROLLBACK_FAILED", "The newly created output sheet could not be deleted."
        Next
    Else
        oldLast = CLng(snap("OldLast")): oldCols = CLng(snap("OldCols"))
        newLast = CLng(snap("NewLast")): newCols = CLng(snap("NewCols"))
        Set saved = snap("Backup")
        ReaderTransferSnapshot saved, ws, snap, False
        For Each area In ReaderRangeDifference(ws, newLast, newCols, oldLast, oldCols)
            If Application.WorksheetFunction.CountA(area) <> 0 Then RaiseReaderError "OUTPUT_ROLLBACK_FAILED", "Clearing the new output area could not be confirmed."
        Next
        ReaderRestoreDimensions ws, snap
        ReaderSetOutputTag ws, CStr(snap("OldTag"))
    End If
    ReaderRestoreOutput = True
    Exit Function
Failed:
    number = Err.Number: source = Err.Source: description = Err.Description
    ReaderRecordFailure "OUTPUT_ROLLBACK_FAILED", "Restoring the output values could not be confirmed: " & CStr(snap("Name")), "ROLLBACK", number, source, description, 3, "WORKBOOK"
End Function
Private Sub ReaderCaptureOutput(ByVal snap As Object, ByRef backup As Workbook, ByVal saved As Worksheet)
    Dim ws As Worksheet
    Set ws = snap("Sheet")
    If ws Is Nothing Then Exit Sub
    ReaderCaptureDimensions ws, snap
    If saved Is Nothing Then
        Set backup = Application.Workbooks.Add(xlWBATWorksheet)
        Set saved = backup.Worksheets(1)
        If backup.Date1904 <> ws.Parent.Date1904 Then backup.Date1904 = ws.Parent.Date1904
        saved.Name = CStr(snap("Name"))
        saved.CustomProperties.Add Name:="PdfReaderPQBackupTarget", Value:=ws.Parent.Name & "!" & ws.Name
        saved.CustomProperties.Add Name:="PdfReaderPQBackupTag", Value:=CStr(snap("OldTag"))
    End If
    Set snap("Backup") = saved
    ReaderTransferSnapshot ws, saved, snap, True
End Sub

Private Sub ReaderTransferSnapshot(ByVal original As Worksheet, ByVal dest As Worksheet, ByVal snap As Object, ByVal capturing As Boolean)
    Dim areas As Collection, area As Range
    Dim oldLast As Long, oldCols As Long, newLast As Long, newCols As Long
    Dim splitAtMerges As Boolean, plainCopy As Boolean
    oldLast = CLng(snap("OldLast")): oldCols = CLng(snap("OldCols"))
    newLast = CLng(snap("NewLast")): newCols = CLng(snap("NewCols"))
    Set areas = New Collection
    If oldLast >= newLast And oldCols >= newCols Then
        areas.Add original.Cells(1, 1).Resize(oldLast, oldCols)
    ElseIf newLast >= oldLast And newCols >= oldCols Then
        areas.Add original.Cells(1, 1).Resize(newLast, newCols)
    Else
        ' An L-shaped union has an unowned corner. Copy only the two owned rectangles.
        Set areas = ReaderRangeDifference(original, newLast, newCols, oldLast, oldCols)
        areas.Add original.Cells(1, 1).Resize(oldLast, oldCols)
        splitAtMerges = True
    End If
    ' Direct Range.Copy is safe for plain cells. Never let it copy a worksheet object.
    plainCopy = (original.Shapes.Count = 0)
    For Each area In areas
        dest.Range(area.Address).UnMerge
    Next
    For Each area In areas
        ReaderSnapshotArea area, dest, splitAtMerges, plainCopy
    Next
    For Each area In areas
        ReaderVerifyCopiedArea area, dest.Range(area.Address), capturing
    Next
End Sub
' Only this procedure may publish a report. A hidden stage and backup are
' supplied by the host when available. Otherwise use a temporary backup book.
Private Sub ReaderCommitReport(ByRef dest As OUTPUT_DESTINATION, ByRef plan As ReaderReport, _
        ByVal snap As Object, ByVal stage As Worksheet, ByVal saved As Worksheet)
    Dim targetWb As Workbook, backup As Workbook, sheet As Worksheet
    Dim critical As Boolean, changed As Boolean, rollbackFailed As Boolean
    Dim number As Long, source As String, description As String, recovery As String
    On Error GoTo Failed
    mCommitState = "UNTOUCHED"
    Set targetWb = dest.Book
    critical = True
    ReaderBeginCritical
    If Not stage Is Nothing Then
        ReaderRenderReport stage, plan
        ReaderVerifyReport stage, plan
    End If
    ReaderCaptureOutput snap, backup, saved
    ReaderPublishBody targetWb, snap, plan, stage
    Set sheet = snap("Sheet")
    ReaderVerifyReport sheet, plan
    mCommitState = "PUBLISHED"
    ReaderApplyOutputVisibility sheet, dest.ShowSheet
    If CBool(snap("Created")) Then ReaderConfigureOutputView sheet
    GoTo Cleanup
Failed:
    number = Err.Number: source = Err.Source: description = Err.Description
    ReaderRecordFailure ReaderOutputErrorCode(number, source), description, "OUTPUT", number, source, description
    Resume Rollback
Rollback:
    On Error GoTo RecoveryFailed
    If Not snap Is Nothing Then
        changed = CBool(snap("Changed")) Or CBool(snap("Created"))
        If changed Then rollbackFailed = Not ReaderRestoreOutput(snap, targetWb)
    End If
    If rollbackFailed Then
        mCommitState = "ROLLBACK_FAILED"
        recovery = "The previous output values could not be restored. Do not overwrite this workbook; check the remaining output and the backup values."
        If Not saved Is Nothing Then
            recovery = recovery & vbCrLf & saved.Name
        ElseIf Not backup Is Nothing Then
            recovery = recovery & vbCrLf & "Backup workbook: " & backup.Name
        End If
        ReaderBlockOutput recovery
    ElseIf changed Then
        mCommitState = "ROLLED_BACK"
    End If
    GoTo Cleanup
RecoveryFailed:
    rollbackFailed = True: mCommitState = "ROLLBACK_FAILED"
    ReaderRecordFailure "OUTPUT_ROLLBACK_FAILED", Err.Description, "ROLLBACK", Err.Number, Err.Source, Err.Description, 3, "WORKBOOK"
    ReaderBlockOutput "Output recovery could not be completed. Do not overwrite this workbook; inspect the remaining backup workbook and output values."
    Resume Cleanup
Cleanup:
    On Error GoTo 0
    If Not rollbackFailed Then
        ReaderCloseOwnedWorkbook backup, "output value backup workbook"
    End If
    If critical Then ReaderEndCritical
    If number <> 0 Then Err.Raise number, source, description
End Sub

Private Sub ReaderPublishBody(ByVal wb As Workbook, ByVal snap As Object, ByRef plan As ReaderReport, ByVal stage As Worksheet)
    Dim ws As Worksheet, area As Range, oldLast As Long, oldCols As Long, newLast As Long, newCols As Long
    Set ws = snap("Sheet")
    oldLast = CLng(snap("OldLast")): oldCols = CLng(snap("OldCols"))
    newLast = CLng(snap("NewLast")): newCols = CLng(snap("NewCols"))
    If ws Is Nothing Then
        Set ws = wb.Worksheets.Add(After:=wb.Sheets(wb.Sheets.Count))
        Set snap("Sheet") = ws: snap("Created") = True
        ws.Name = CStr(snap("Name"))
    End If
    snap("Changed") = True: mCommitState = "WRITING"
    If oldLast > 0 Then ws.Range("A1").Resize(oldLast, oldCols).UnMerge
    Set area = ws.Range("A1").Resize(newLast, newCols)
    area.UnMerge
    If stage Is Nothing Then
        ReaderRenderReport ws, plan
    Else
        ReaderCopyStage stage, ws, plan
    End If
    If oldLast > 0 Then
        For Each area In ReaderRangeDifference(ws, oldLast, oldCols, newLast, newCols)
            area.Clear
        Next
    End If
    ReaderSetOutputTag ws, READER_OUTPUT_TAG & "|" & CStr(snap("Role")) & "|" & CStr(newLast) & "|" & CStr(newCols)
End Sub
Private Sub ReaderRenderReport(ByVal ws As Worksheet, ByRef plan As ReaderReport)
    Dim area As Range, key As Variant
    Set area = ws.Range("A1").Resize(plan.LastRow, plan.Cols)
    area.NumberFormat = "@"
    area.Value2 = plan.Data
    If plan.Mode = PDF_OUTPUT_LAYOUT Then
        For Each key In Array(4, 5, 6, 8)
            ws.Cells(CLng(key), 1).Resize(1, 8).Merge
        Next
        For Each key In plan.MergedRows.Keys
            ws.Cells(CLng(key), 1).Resize(1, CLng(plan.MergedRows(key))).Merge
        Next
    End If
    ReaderStyleOutput ws, plan
    If plan.Mode = PDF_OUTPUT_LAYOUT Then EngineFormatLayout ws, plan
End Sub

Private Sub ReaderCopyStage(ByVal stage As Worksheet, ByVal ws As Worksheet, ByRef plan As ReaderReport)
    Dim c As Long, heights As Variant, width As Double
    For c = 1 To plan.Cols
        width = stage.Columns(c).ColumnWidth
        ws.Columns(c).ColumnWidth = width
        If Abs(ws.Columns(c).ColumnWidth - width) > 0.001 Then RaiseReaderError "OUTPUT_VERIFY_FAILED", "Could not verify the column widths."
    Next
    stage.Range("A1").Resize(plan.LastRow, plan.Cols).Copy Destination:=ws.Range("A1")
    ' Restore the varying header and layout heights. Flat bodies have a single height.
    If plan.Mode = PDF_OUTPUT_LAYOUT Then
        heights = ReaderCaptureRowHeights(stage, 1, plan.LastRow)
    Else
        heights = ReaderCaptureRowHeights(stage, 1, 8)
        ReaderApplyRowHeights ws, READER_OUTPUT_FIRST_ROW, plan.LastRow, 18#
    End If
    ' Hidden and visible sheets may use different pixel grids.
    ReaderRestoreRowHeights ws, heights, 0.375
End Sub

Private Sub ReaderStyleOutput(ByVal ws As Worksheet, ByRef plan As ReaderReport)
    Dim last As Long, cols As Long, area As Range, widths As Variant
    Dim c As Long, isLayout As Boolean
    On Error GoTo Failed
    last = plan.LastRow: cols = plan.Cols: isLayout = (plan.Mode = PDF_OUTPUT_LAYOUT)
    Set area = ws.Range("A1").Resize(last, cols)
    With area
        With .Font
            .Name = "Yu Gothic UI": .Size = 10: .Bold = False: .Color = RGB(32, 44, 64)
        End With
        .Interior.Pattern = xlNone
        .Borders.LineStyle = xlNone: .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlTop: .WrapText = False
    End With
    ReaderApplyRowHeights ws, 1, last, 18#
    ws.Tab.Color = RGB(52, 70, 99)
    With ws.Range("A2")
        .Font.Size = 16: .Font.Bold = True: .Font.Color = RGB(38, 54, 80)
    End With
    If Not ws.Rows(2).Hidden Then ws.Rows(2).RowHeight = 32
    With ws.Range("A3").Resize(1, IIf(isLayout, 8, cols)).Borders(xlEdgeBottom)
        .LineStyle = xlContinuous: .Weight = xlThin: .Color = RGB(201, 210, 224)
    End With
    ws.Range("A6").Font.Color = RGB(89, 103, 122)
    If isLayout Then
        widths = plan.Widths
        For c = 1 To cols
            If Not ws.Columns(c).Hidden Then ws.Columns(c).ColumnWidth = CDbl(widths(c))
        Next
        ws.Range("A4:H6").WrapText = True
        ReaderApplyRowHeights ws, 4, 6, 34#
        ws.Range("A9").Resize(last - 8, cols).WrapText = True
    Else
        ws.Range("B9").Resize(last - 8, IIf(cols = 5, 4, 2)).NumberFormat = "0"
        widths = ReaderColumnWidths(cols)
        For c = 1 To cols
            If Not ws.Columns(c).Hidden Then ws.Columns(c).ColumnWidth = CDbl(widths(c - 1))
        Next
        ws.Range("A8").Resize(1, cols).HorizontalAlignment = xlCenter
    End If
    With ws.Range("A8").Resize(1, IIf(isLayout, 8, cols))
        .Interior.Color = RGB(52, 70, 99): .Font.Color = RGB(255, 255, 255)
        .Font.Bold = True: .VerticalAlignment = xlCenter
        If Not ws.Rows(8).Hidden Then .RowHeight = 26
    End With
    Exit Sub
Failed:
    ReaderWarn "Some output formatting could not be applied: " & ws.Name & " / " & Err.Description
End Sub
Private Function ReaderMatchesPlannedCell(ByRef wanted As Variant, ByRef actual As Variant) As Boolean
    Dim wLen As Long
    If IsEmpty(wanted) And IsEmpty(actual) Then
        ReaderMatchesPlannedCell = True
        Exit Function
    End If
    If VarType(wanted) = vbString Then
        wLen = Len(wanted)
        If wLen >= 2 Then
            If AscW(wanted) = 39 Then
                If VarType(actual) <> vbString Then Exit Function
                If Len(actual) <> wLen - 1 Then Exit Function
                ReaderMatchesPlannedCell = (InStr(2, CStr(wanted), CStr(actual), vbBinaryCompare) = 2)
                Exit Function
            End If
        End If
    End If
    ReaderMatchesPlannedCell = ReaderSameCellValue(wanted, actual)
End Function

Private Sub ReaderVerifyReport(ByVal ws As Worksheet, ByRef plan As ReaderReport)
    Dim key As Variant
    ReaderVerifyValues ws, plan.Data
    If plan.Mode = PDF_OUTPUT_LAYOUT Then
        For Each key In Array(4, 5, 6, 8)
            ReaderVerifyMergedRow ws, CLng(key), 8, plan.Cols
        Next
        For Each key In plan.MergedRows.Keys
            ReaderVerifyMergedRow ws, CLng(key), CLng(plan.MergedRows(key)), plan.Cols
        Next
        EngineVerifyLayout ws, plan
    Else
        ReaderVerifyUnmerged ws.Range("A1").Resize(plan.LastRow, plan.Cols)
    End If
End Sub

Private Sub ReaderVerifyMergedRow(ByVal ws As Worksheet, ByVal r As Long, ByVal width As Long, ByVal cols As Long)
    Dim merged As Range
    Set merged = ws.Cells(r, 1).MergeArea
    If merged.Row <> r Or merged.Column <> 1 Or merged.Rows.Count <> 1 Or merged.Columns.Count <> width Then _
        RaiseReaderError "OUTPUT_VERIFY_FAILED", "Could not verify the range of a page heading."
    If width < cols Then ReaderVerifyUnmerged ws.Cells(r, width + 1).Resize(1, cols - width)
End Sub

Private Sub ReaderVerifyValues(ByVal ws As Worksheet, ByRef expected As Variant)
    Dim area As Range, chunk As Range, actual As Variant
    Dim first As Long, count As Long, rowsN As Long, cols As Long, r As Long, c As Long
    rowsN = UBound(expected, 1): cols = UBound(expected, 2)
    Set area = ws.Cells(1, 1).Resize(rowsN, cols)
    ReaderAssertNoOutputFormula area
    ' Keep the worksheet readback bounded even on 32-bit Excel.
    For first = 1 To rowsN Step 4096
        count = rowsN - first + 1
        If count > 4096 Then count = 4096
        Set chunk = area.Cells(first, 1).Resize(count, cols)
        ReaderReadBlockValues chunk, actual
        For r = 1 To count
            For c = 1 To cols
                If Not ReaderMatchesPlannedCell(expected(first + r - 1, c), actual(r, c)) Then
                    RaiseReaderError "OUTPUT_VERIFY_FAILED", "Could not verify the text or numbers in the worksheet: " & ws.Name & "!" & chunk.Cells(r, c).Address(False, False)
                End If
            Next c
        Next r
        ReaderCheckCancel
    Next first
End Sub
Private Sub ReaderApplyOutputVisibility(ByVal sheet As Worksheet, ByVal showSheet As Boolean)
    If showSheet Then
        ReaderSetOutputVisibility sheet, xlSheetVisible
    Else
        ReaderSetOutputVisibility sheet, xlSheetHidden
    End If
End Sub

Private Sub ReaderSetOutputVisibility(ByVal ws As Worksheet, ByVal value As XlSheetVisibility)
    On Error GoTo Failed
    ws.Visible = value
    If ws.Visible <> value Then RaiseReaderError "OUTPUT_VERIFY_FAILED", "Could not verify the visibility of the result sheets."
    Exit Sub
Failed:
    ReaderWarn "The output sheet visibility could not be changed: " & ws.Name & " / " & Err.Description
End Sub

Private Sub ReaderConfigureOutputView(ByVal ws As Worksheet)
    Dim view As Window
    On Error GoTo Failed
    If ws.Visible <> xlSheetVisible Or ws.Parent.Windows.Count = 0 Then Exit Sub
    Set view = ws.Parent.Windows(1)
    If Not view.Visible Then Exit Sub
    view.Activate: ws.Activate
    view.FreezePanes = False: view.SplitColumn = 0: view.SplitRow = 8: view.FreezePanes = True
    view.DisplayGridlines = False: view.Zoom = 90
    ws.Range("A9").Select
    Exit Sub
Failed:
    ReaderWarn "Some output view settings could not be applied: " & ws.Name & " / " & Err.Description
End Sub

Private Function ReaderFindWorksheet(ByVal wb As Workbook, ByVal name As String) As Worksheet
    Dim sh As Object
    For Each sh In wb.Sheets
        If StrComp(CStr(sh.Name), name, vbTextCompare) = 0 Then
            If TypeName(sh) <> "Worksheet" Then RaiseReaderError "SHEET_TYPE_CONFLICT", "A non-worksheet sheet has the same name as an output sheet: " & name
            Set ReaderFindWorksheet = sh
            Exit Function
        End If
    Next
End Function
