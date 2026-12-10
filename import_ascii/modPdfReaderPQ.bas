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


' Public APIs retain their names, parameters and existing data keys.
' Generated output ranges are dedicated to this library. Custom formatting,
' comments and formulas inside those ranges are not preserved.
' Synchronous Power Query does not guarantee immediate Esc cancellation.

Private Const MODULE_NAME As String = "modPdfReaderPQ"
Private Const MODULE_VERSION As String = "1.03"
Private Const PQ_USE_TEXT_LENGTH As Boolean = True
Private Const PQ_DEBUG_TIMING As Boolean = False
Private Const DEFAULT_SHOW_TEXT As Boolean = True
Private Const DEFAULT_SHOW_LAYOUT As Boolean = True
Private Const SHEET_NAME_TEXT As String = "PDF Text"
Private Const SHEET_NAME_LAYOUT As String = "PDF Layout"
Private Const COLUMN_JOIN_DELIMITER As String = " "
Private Const TEMP_QUERY_NAME As String = "__TempPdfQueryReader__"
Private Const PQ_CELL_PREFIX As String = "|"
' Include the transfer prefix without reaching the observed truncation boundary.
Private Const EXCEL_MAX_CELL_CHARS As Long = 32765
Private Const MAX_PQ_ROWS As Long = 100000
Private Const MAX_PQ_COLUMNS As Long = 256
Private Const MAX_PQ_CELLS As Long = 2000000
Private Const MAX_PQ_TEXT_CHARS As Long = 16000000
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
Private mReadBook As Workbook
Private mReadCloseAttempted As Boolean

Private Const PQ_OUTPUT_PROPERTY As String = "PdfReaderPQOutput"
Private Const PQ_OUTPUT_TAG As String = "PQP1"
Private Const PQ_OUTPUT_FIRST_ROW As Long = 9
Private Const PQ_OUTPUT_MAX_ROWS As Long = 100000
Private Const PQ_OUTPUT_MAX_COLS As Long = 120
Private Const PQ_OUTPUT_MAX_CELLS As Double = 2000000#
Public Function PDF_ReadText( _
    Optional ByVal pdfPath As Variant, _
    Optional ByVal showText As Variant, _
    Optional ByVal showLayout As Variant) As Boolean

    Dim result As Object
    If IsMissing(showText) Then showText = DEFAULT_SHOW_TEXT
    If IsMissing(showLayout) Then showLayout = DEFAULT_SHOW_LAYOUT
    Set result = PQRun(pdfPath, IsMissing(pdfPath), True, showText, showLayout, True)
    If Not result Is Nothing Then PDF_ReadText = CBool(result("Success"))
End Function

Public Function PDF_ReadTextFromPath( _
    ByVal pdfPath As String, _
    Optional ByVal showProgress As Boolean = True) As Object

    Set PDF_ReadTextFromPath = PQRun(pdfPath, False, False, False, False, showProgress)
End Function

Public Function PDF_GetLastError() As Object
    Dim result As Object
    On Error GoTo Unavailable
    Set result = CreateObject("Scripting.Dictionary")
    PQCopyDiagnostics result
    Set PDF_GetLastError = result
Unavailable:
End Function

Private Function PQRun( _
    ByVal pathArgument As Variant, ByVal choosePath As Boolean, ByVal writeSheets As Boolean, _
    ByVal textOption As Variant, ByVal layoutOption As Variant, ByVal showProgress As Boolean) As Object

    Dim state As APP_SESSION_STATE, result As Object
    Dim cleanPath As String, code As String, message As String
    Dim showText As Boolean, showLayout As Boolean, pathValid As Boolean
    Dim accepted As Boolean, completed As Boolean, finishing As Boolean
    Dim number As Long, source As String, description As String
    On Error GoTo Failed
    If mBusy Then
        Set result = CreateEmptyResult("")
        If VarType(pathArgument) = vbString Then result("PdfPath") = Trim$(CStr(pathArgument))
        result("ErrorCode") = "BUSY"
        result("ErrorMessage") = "Another PDF is being read."
        result("Severity") = 2&: result("ErrorStage") = "ENTRY"
        Set PQRun = result
        Exit Function
    End If
    mBusy = True: accepted = True
    ClearLastError
    mCommitState = "UNTOUCHED": mCurrentStage = "VALIDATE"
    Set result = CreateEmptyResult("")
    If Len(mRecoveryGlobal) > 0 Then
        PQRecordFailure "RECOVERY_REQUIRED", mRecoveryGlobal, "ENTRY", 0, "", "", 3, "MODULE_SESSION"
        GoTo Finish
    End If
    If writeSheets And Len(mRecoveryOutput) > 0 Then
        PQRecordFailure "OUTPUT_RECOVERY_REQUIRED", mRecoveryOutput, "ENTRY", 0, "", "", 3, "WORKBOOK"
        GoTo Finish
    End If
    mReadCloseAttempted = False
    If IsWorksheetFormulaCall() Then
        RaiseReaderError "INVALID_CALL", "Call this library from a VBA macro, not from a worksheet formula."
    End If
    If writeSheets Then
        If Not ResolveBooleanOption(textOption, showText) Then
            RaiseReaderError "INVALID_OPTION", "Specify True or False for showText."
        End If
        If Not ResolveBooleanOption(layoutOption, showLayout) Then
            RaiseReaderError "INVALID_OPTION", "Specify True or False for showLayout."
        End If
        If Not ValidateTargetWorkbookForWrite(ThisWorkbook, showText, showLayout, code, message) Then GoTo Rejected
    End If
    If choosePath Then
        If Not ChoosePdfFileDialog(cleanPath, code, message) Then GoTo Rejected
    ElseIf Not ResolvePathArgument(pathArgument, cleanPath) Then
        RaiseReaderError "EMPTY_PATH", "Specify a nonempty PDF file path."
    End If
    result("PdfPath") = cleanPath
    pathValid = ValidatePdfFilePath(cleanPath, code, message)
    result("PdfPath") = cleanPath
    If Not pathValid Then GoTo Rejected
    BeginAppSession state, showProgress
    PQSetStage "READ_PDF"
    PQCheckCancel
    If writeSheets Then
        ReadPdfCore cleanPath, False, PQ_OUTPUT_MAX_ROWS - (PQ_OUTPUT_FIRST_ROW - 1), _
            PQ_OUTPUT_MAX_COLS, PQ_OUTPUT_MAX_CELLS, result, Not writeSheets
    Else
        ReadPdfCore cleanPath, True, MAX_PQ_ROWS, MAX_PQ_COLUMNS, CDbl(MAX_PQ_CELLS), result, Not writeSheets
    End If
    If mSeverity >= 2 Or Not CBool(result("Success")) Then GoTo Finish
    PQCheckCancel
    If writeSheets Then
        PQSetStage "WRITE_OUTPUT"
        PQBeginCalculation state
        WriteResultToWorkbook ThisWorkbook, result, showText, showLayout
    End If
    completed = True
    GoTo Finish
Rejected:
    PQRecordFailure code, message, mCurrentStage, 0, "", ""
Finish:
    finishing = True: mInFinish = True
    EndAppSession state
ReturnResult:
    Set result = PQFinalizeResult(result, completed)
    mInFinish = False: mBusy = False
    Set PQRun = result
    Exit Function
Failed:
    number = Err.Number: source = Err.Source: description = Err.Description
    If Not accepted Then
        Set PQRun = Nothing
        Exit Function
    End If
    ResolveRuntimeError number, description, source, "UNEXPECTED_ERROR", code, message
    If finishing Then
        PQRecordFailure code, message, "CLEANUP", number, source, description, 3, "MODULE_SESSION"
        Resume ReturnResult
    End If
    PQRecordFailure code, message, mCurrentStage, number, source, description
    Resume Finish
End Function
Private Sub BeginAppSession(ByRef state As APP_SESSION_STATE, ByVal manageStatusBar As Boolean)
    Dim value As Variant
    mCurrentStage = "SETUP"
    state.prevCancel = Application.EnableCancelKey
    state.hasCancel = True: mSessionActive = True
    mLastCancelCheckMs = NowMs()
    mCritical = False: mInFinish = False: mStatusStage = "": mStatusWritable = False
    Application.EnableCancelKey = xlErrorHandler
    state.prevEvents = Application.EnableEvents
    If state.prevEvents Then
        state.hasEvents = True
        Application.EnableEvents = False
    End If
    state.prevAlerts = Application.DisplayAlerts
    If state.prevAlerts Then
        state.hasAlerts = True
        Application.DisplayAlerts = False
    End If
    If PQCaptureOptional("ScreenUpdating", value) Then
        state.prevScreen = CBool(value)
        If state.prevScreen Then
            state.hasScreen = True
            PQSetOptional "ScreenUpdating", False
        End If
    End If
    PQCaptureView state
    If manageStatusBar Then
        If PQCaptureOptional("StatusBar", value) Then
            state.prevStatus = value: state.hasStatus = True: mStatusWritable = True
        End If
        If PQCaptureOptional("DisplayStatusBar", value) Then
            state.prevDisplayStatus = CBool(value)
            If Not state.prevDisplayStatus Then
                state.hasDisplayStatus = True
                PQSetOptional "DisplayStatusBar", True
            End If
        End If
    End If
End Sub

Private Sub PQBeginCalculation(ByRef state As APP_SESSION_STATE)
    Dim value As Variant, previous As Long, attempted As Boolean
    Dim number As Long, source As String, description As String
    On Error GoTo Failed
    If Not PQCaptureOptional("Calculation", value) Then Exit Sub
    previous = CLng(value)
    If previous = xlCalculationManual Then Exit Sub
    attempted = True
    PQSetOptional "Calculation", xlCalculationManual
    If PQCaptureOptional("Calculation", value) Then
        If CLng(value) = xlCalculationManual Then
            state.prevCalc = previous
            state.hasCalc = True
            Exit Sub
        End If
        If CLng(value) = previous Then Exit Sub
    End If
    ' If Excel cannot confirm the new setting, restore the original immediately.
    PQRestoreCritical "Calculation", previous
    Exit Sub
Failed:
    number = Err.Number: source = Err.Source: description = Err.Description
    If attempted And Not state.hasCalc Then PQRestoreCritical "Calculation", previous
    Err.Raise number, source, description
End Sub

Private Sub EndAppSession(ByRef state As APP_SESSION_STATE)
    If Not mSessionActive And Not state.hasCancel Then Exit Sub
    PQSetStage "CLEANUP"
    PQDisableCancellationForCleanup
    If Not mReadCloseAttempted Then
        mReadCloseAttempted = True
        PQCloseOwnedWorkbook mReadBook, "PDF reading"
    End If
    PQRestoreView state
    If state.hasCalc Then PQRestoreCritical "Calculation", state.prevCalc
    If state.hasEvents Then PQRestoreCritical "EnableEvents", state.prevEvents
    If state.hasAlerts Then PQRestoreCritical "DisplayAlerts", state.prevAlerts
    If state.hasScreen Then PQSetOptional "ScreenUpdating", state.prevScreen
    If state.hasStatus Then PQSetOptional "StatusBar", state.prevStatus
    If state.hasDisplayStatus Then PQSetOptional "DisplayStatusBar", state.prevDisplayStatus
    If state.hasCancel Then PQRestoreCritical "EnableCancelKey", state.prevCancel
    mSessionActive = False: mStatusWritable = False: mStatusStage = "": mCritical = False
End Sub

Private Sub PQSetStage(ByVal stage As String)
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
    PQWarn "StatusBar: " & CStr(number) & " " & description
End Sub

Private Sub PQCheckCancel()
    Dim currentMs As Double
    If Not mSessionActive Or mCritical Or mInFinish Then Exit Sub
    currentMs = NowMs()
    If ElapsedMs(mLastCancelCheckMs, currentMs) >= 100# Then
        mLastCancelCheckMs = currentMs
        DoEvents
    End If
End Sub

Private Sub PQBeginCritical()
    mCritical = True
    Application.EnableCancelKey = xlDisabled
End Sub

Private Sub PQEndCritical()
    If mSessionActive And Not mInFinish Then PQRestoreCritical "EnableCancelKey", xlErrorHandler
    mCritical = False
End Sub

Private Sub PQDisableCancellationForCleanup()
    Dim number As Long, source As String, description As String
    On Error Resume Next
    Err.Clear
    PQBeginCritical
    number = Err.Number: source = Err.Source: description = Err.Description
    Err.Clear
    On Error GoTo 0
    If number <> 0 Then
        PQRecordFailure "CLEANUP_FAILED", "Cancellation could not be controlled during cleanup.", _
            "CLEANUP", number, source, description, 3, "MODULE_SESSION"
    End If
End Sub

Private Sub PQRestoreCritical(ByVal name As String, ByVal value As Variant)
    Dim actual As Variant, number As Long, source As String, description As String
    On Error GoTo Failed
    CallByName Application, name, VbLet, value
    actual = CallByName(Application, name, VbGet)
    If actual <> value Then RaiseReaderError "CLEANUP_FAILED", name & " did not match its saved value."
    Exit Sub
Failed:
    number = Err.Number: source = Err.Source: description = Err.Description
    PQRecordFailure "CLEANUP_FAILED", name & " could not be restored. " & description, _
        "RESTORE_" & UCase$(name), number, source, description, 3, "MODULE_SESSION"
End Sub

Private Function PQCaptureOptional(ByVal name As String, ByRef value As Variant) As Boolean
    Dim number As Long, source As String, description As String
    On Error GoTo Unavailable
    value = CallByName(Application, name, VbGet)
    PQCaptureOptional = True
    Exit Function
Unavailable:
    number = Err.Number: source = Err.Source: description = Err.Description
    If number = 18 And Not mCritical And Not mInFinish Then Err.Raise number, source, description
    PQWarn name & ": " & CStr(number) & " " & description
End Function

Private Sub PQSetOptional(ByVal name As String, ByVal value As Variant)
    Dim number As Long, source As String, description As String
    On Error GoTo Unavailable
    CallByName Application, name, VbLet, value
    Exit Sub
Unavailable:
    number = Err.Number: source = Err.Source: description = Err.Description
    If number = 18 And Not mCritical And Not mInFinish Then Err.Raise number, source, description
    PQWarn name & ": " & CStr(number) & " " & description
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
    PQWarn "View: " & CStr(number) & " " & description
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
    PQWarn "View: " & CStr(Err.Number) & " " & Err.Description
End Sub

Private Function WorkbookIsOpen(ByVal target As Workbook) As Boolean
    Dim wb As Workbook
    If target Is Nothing Then Exit Function
    For Each wb In Application.Workbooks
        If wb Is target Then WorkbookIsOpen = True: Exit Function
    Next wb
End Function

Private Function PQCloseOwnedWorkbook(ByRef wb As Workbook, ByVal purpose As String) As Boolean
    Dim name As String, number As Long, source As String, description As String
    On Error GoTo Failed
    If wb Is Nothing Then PQCloseOwnedWorkbook = True: Exit Function
    name = wb.Name
    If wb Is ThisWorkbook Then RaiseReaderError "CLEANUP_FAILED", "The output workbook cannot be closed as a temporary workbook."
    If WorkbookIsOpen(wb) Then wb.Close SaveChanges:=False
    If WorkbookIsOpen(wb) Then RaiseReaderError "CLEANUP_FAILED", "The temporary workbook could not be closed."
    Set wb = Nothing
    PQCloseOwnedWorkbook = True
    Exit Function
Failed:
    number = Err.Number: source = Err.Source: description = Err.Description
    PQRecordFailure "CLEANUP_FAILED", purpose & " / " & name & ": " & description, _
        "CLOSE_TEMP", number, source, description, 3, "MODULE_SESSION"
End Function
Private Sub ClearLastError()
    mLastErrorCode = "": mLastErrorMessage = "": mSeverity = 0
    mErrorStage = "": mNativeNumber = 0: mNativeSource = "": mNativeDescription = ""
    mWarnings = "": mRecoveryScope = ""
End Sub

Private Sub PQRecordFailure( _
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

Private Sub PQWarn(ByVal message As String)
    AppendDetail mWarnings, message
    If mSeverity = 0 Then mSeverity = 1
End Sub

Private Sub PQBlockOutput(ByVal recoveryMessage As String)
    mRecoveryOutput = recoveryMessage
    PQRecordFailure "OUTPUT_RECOVERY_REQUIRED", recoveryMessage, "ROLLBACK", 0, "", "", 3, "WORKBOOK"
End Sub

Private Sub PQCopyDiagnostics(ByVal result As Object)
    result("ErrorCode") = mLastErrorCode: result("ErrorMessage") = mLastErrorMessage
    result("Severity") = mSeverity: result("ErrorStage") = mErrorStage
    result("NativeErrorNumber") = mNativeNumber: result("NativeErrorSource") = mNativeSource
    result("NativeErrorDescription") = mNativeDescription: result("Warnings") = mWarnings
    result("RecoveryRequired") = (mSeverity = 3): result("RecoveryScope") = mRecoveryScope
    If Len(mCommitState) = 0 Then result("OutputState") = "UNTOUCHED" Else result("OutputState") = mCommitState
End Sub

Private Function CreateEmptyResult(ByVal pdfPath As String) As Object
    Dim result As Object
    Set result = CreateObject("Scripting.Dictionary")
    result("Success") = False: result("ErrorCode") = "": result("ErrorMessage") = ""
    result("PdfPath") = pdfPath: result("Text") = "": result("PageCount") = 0&
    result("RawRows") = Empty
    Set result("Tables") = New Collection: Set result("TableInfo") = New Collection
    result("Severity") = 0&: result("ErrorStage") = ""
    result("NativeErrorNumber") = 0&: result("NativeErrorSource") = "": result("NativeErrorDescription") = ""
    result("Warnings") = "": result("RecoveryRequired") = False
    result("RecoveryScope") = "": result("OutputState") = "UNTOUCHED"
    Set CreateEmptyResult = result
End Function

Private Sub FailResult(ByRef result As Object, ByVal errCode As String, ByVal errMsg As String)
    PQRecordFailure errCode, errMsg, mCurrentStage, 0, "", ""
    result("Success") = False: result("ErrorCode") = errCode: result("ErrorMessage") = errMsg
    result("Text") = "": result("PageCount") = 0&: result("RawRows") = Empty
    Set result("Tables") = New Collection: Set result("TableInfo") = New Collection
End Sub

Private Function PQFinalizeResult(ByVal result As Object, ByVal completed As Boolean) As Object
    Dim number As Long, source As String, description As String
    On Error GoTo Unavailable
    If Not completed And mSeverity < 2 Then
        PQRecordFailure "UNEXPECTED_ERROR", "Could not retrieve the extraction result.", mCurrentStage, 0, "", ""
    End If
    If result Is Nothing Then Exit Function
    result("Success") = (completed And mSeverity < 2)
    If Not CBool(result("Success")) Then
        result("Text") = "": result("PageCount") = 0&: result("RawRows") = Empty
        Set result("Tables") = New Collection: Set result("TableInfo") = New Collection
    End If
    PQCopyDiagnostics result
    Set PQFinalizeResult = result
    Exit Function
Unavailable:
    number = Err.Number: source = Err.Source: description = Err.Description
    PQRecordFailure "UNEXPECTED_ERROR", "The return data could not be created.", "RETURN_RESULT", number, source, description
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

Private Function FormatCellForSheet(ByRef s As String) As String
    If Len(s) = 0 Then Exit Function
    If Len(s) > EXCEL_MAX_CELL_CHARS Then
        RaiseReaderError "CELL_TEXT_TOO_LONG", "Text to be written exceeds the worksheet cell limit. Text will not be truncated."
    End If
    FormatCellForSheet = "'" & s
End Function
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
    ByVal cleanPath As String, ByVal includeTables As Boolean, _
    ByVal maxRows As Long, ByVal maxCols As Long, ByVal maxCells As Double, _
    ByRef result As Object, ByVal buildFullText As Boolean)

    Dim rawData As Variant
    Dim number As Long, source As String, description As String
    Dim code As String, message As String
    Dim t As Double, queryOK As Boolean
    If PQ_DEBUG_TIMING Then t = NowMs()
    queryOK = ExecutePdfPowerQuery(cleanPath, includeTables, maxRows, maxCols, maxCells, rawData)
    PQTimerLog "ExecutePdfPowerQuery", t
    If Not queryOK Then Exit Sub
    If mSeverity >= 2 Then Exit Sub
    On Error GoTo Failed
    PQSetStage "PARSE_DATA"
    PQCheckCancel
    If PQ_DEBUG_TIMING Then t = NowMs()
    ParsePowerQueryData rawData, result, maxRows, maxCols, maxCells, buildFullText
    PQTimerLog "ParsePowerQueryData", t
    Exit Sub
Failed:
    number = Err.Number: source = Err.Source: description = Err.Description
    ResolveRuntimeError number, description, source, "INVALID_RESULT", code, message
    PQRecordFailure code, message, "PARSE_DATA", number, source, description
End Sub

Private Function ExecutePdfPowerQuery( _
    ByVal pdfPath As String, ByVal includeTables As Boolean, _
    ByVal maxRows As Long, ByVal maxCols As Long, ByVal maxCells As Double, _
    ByRef outData As Variant) As Boolean

    Dim wsTemp As Worksheet, lo As ListObject
    Dim useImpl13 As Boolean, refreshOK As Boolean
    Dim attempt As Long, rowCount As Long, colCount As Long
    Dim number As Long, source As String, description As String
    Dim code As String, message As String, stage As String

    outData = Empty
    mReadCloseAttempted = False
    On Error GoTo Failed
    stage = "PQ_CREATE_TEMP"
    PQSetStage "READ_PDF"
    PQCheckCancel
    Set mReadBook = Application.Workbooks.Add(xlWBATWorksheet)

    ' Optional settings affect only this owned workbook.
    On Error Resume Next
    Err.Clear
    mReadBook.Queries.FastCombine = True
    number = Err.Number: source = Err.Source: description = Err.Description
    Err.Clear
    On Error GoTo Failed
    If number = 18 Then Err.Raise number, source, description
    If number <> 0 Then PQWarn "Could not change the temporary workbook Power Query setting (" & CStr(number) & "): " & source & ": " & description

    On Error Resume Next
    Err.Clear
    mReadBook.Windows(1).Visible = False
    number = Err.Number: source = Err.Source: description = Err.Description
    Err.Clear
    On Error GoTo Failed
    If number = 18 Then Err.Raise number, source, description
    If number <> 0 Then PQWarn "Could not hide the temporary workbook (" & CStr(number) & "): " & source & ": " & description

    Set wsTemp = mReadBook.Worksheets(1)
    useImpl13 = True
    For attempt = 1 To 2
        stage = "PQ_CREATE_QUERY"
        If attempt > 1 Then CleanupTempQueryArtifacts mReadBook, wsTemp, lo
        mReadBook.Queries.Add Name:=TEMP_QUERY_NAME, Formula:=BuildPdfMCode(pdfPath, useImpl13, includeTables, maxRows, maxCols, maxCells)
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
        stage = "PQ_REFRESH"
        PQCheckCancel
        refreshOK = False
        On Error Resume Next
        Err.Clear
        refreshOK = lo.QueryTable.Refresh(BackgroundQuery:=False)
        number = Err.Number: source = Err.Source: description = Err.Description
        Err.Clear
        On Error GoTo Failed
        If number = 18 Then Err.Raise number, source, description
        If number = 0 Then
            If Not refreshOK Then
                PQRecordFailure "CANCELLED", "Power Query extraction was cancelled.", stage, 0, "", ""
                GoTo Cleanup
            End If
            Exit For
        End If
        If attempt = 1 And useImpl13 And IsImpl13UnsupportedError(description) Then
            PQWarn "Retrying with Power Query compatibility options (" & CStr(number) & "): " & source & ": " & description
            useImpl13 = False
        Else
            ClassifyPowerQueryError number, description, code, message
            PQRecordFailure code, message, stage, number, source, description
            GoTo Cleanup
        End If
    Next attempt

    stage = "PQ_VALIDATE_TRANSFER"
    If lo.QueryTable.FetchedRowOverflow Then RaiseReaderError "PDF_TOO_LARGE", "Power Query output exceeds the worksheet row limit."
    rowCount = lo.ListRows.Count
    colCount = lo.ListColumns.Count
    If colCount < 4 Then RaiseReaderError "INVALID_PQ_SCHEMA", "Power Query output is missing required columns."
    If rowCount > maxRows Or colCount > maxCols + 4 Or CDbl(rowCount) * CDbl(colCount) > maxCells Then
        RaiseReaderError "PDF_TOO_LARGE", "Power Query output exceeds the transfer limits."
    End If
    If rowCount > 0 Then
        If lo.DataBodyRange Is Nothing Then RaiseReaderError "INVALID_PQ_SCHEMA", "The Power Query data range is missing."
        outData = RangeTo2DArray(lo.DataBodyRange)
    End If
    ExecutePdfPowerQuery = True

Cleanup:
    ' Cleanup continues even when cancellation protection itself fails.
    On Error Resume Next
    Err.Clear
    PQBeginCritical
    number = Err.Number: source = Err.Source: description = Err.Description
    Err.Clear
    On Error GoTo 0
    If number <> 0 Then
        PQRecordFailure "CLEANUP_FAILED", "Could not protect cleanup from cancellation.", "PQ_CLEANUP", number, source, description, 3, "MODULE_SESSION"
        ExecutePdfPowerQuery = False
    End If
    Set lo = Nothing
    Set wsTemp = Nothing
    mReadCloseAttempted = True
    If Not PQCloseOwnedWorkbook(mReadBook, "temporary PDF reading workbook") Then ExecutePdfPowerQuery = False
    PQEndCritical
    If Not ExecutePdfPowerQuery Then outData = Empty
    Exit Function

Failed:
    number = Err.Number: source = Err.Source: description = Err.Description
    If number = READER_ERROR Or number = 18 Then
        ResolveRuntimeError number, description, source, "PQ_REFRESH_ERROR", code, message
    Else
        ClassifyPowerQueryError number, description, code, message
    End If
    PQRecordFailure code, message, stage, number, source, description
    ExecutePdfPowerQuery = False
    Resume Cleanup
End Function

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
    If errNum = 18 Then
        outCode = "CANCELLED"
        outMsg = "PDF extraction was interrupted."
    ElseIf InStr(low, "credential") > 0 Or InStr(low, "authentication") > 0 Or _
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
Private Function ChoosePdfFileDialog(ByRef outPath As String, ByRef outCode As String, ByRef outMsg As String) As Boolean
    Dim picker As Object
    Dim number As Long, source As String, description As String
    On Error GoTo Failed
    outPath = "": outCode = "": outMsg = ""
    Set picker = Application.FileDialog(3)
    With picker
        .Title = "Select a PDF file to read"
        .AllowMultiSelect = False
        .Filters.Clear
        .Filters.Add "PDF files", "*.pdf"
        If .Show <> -1 Then
            outCode = "CANCELLED"
            outMsg = "PDF selection was cancelled."
            Exit Function
        End If
        outPath = Trim$(CStr(.SelectedItems(1)))
    End With
    ChoosePdfFileDialog = True
    Exit Function
Failed:
    number = Err.Number: source = Err.Source: description = Err.Description
    If number = 18 Then
        outCode = "CANCELLED"
        outMsg = "PDF selection was interrupted."
    Else
        outCode = "DIALOG_ERROR"
        outMsg = "Could not open the file selection dialog (" & CStr(number) & "): " & description
    End If
    PQRecordFailure outCode, outMsg, "SELECT_FILE", number, source, description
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
    PQRecordFailure "EMPTY_PATH", "Specify a nonempty PDF file path.", "VALIDATE_PATH", number, source, description
End Function

Private Function ResolveBooleanOption(ByVal rawArg As Variant, ByRef outValue As Boolean) As Boolean
    Dim value As Variant
    Dim number As Long, source As String, description As String
    On Error GoTo Invalid
    If IsArray(rawArg) Then Exit Function
    If IsObject(rawArg) Then
        If TypeName(rawArg) <> "Range" Then Exit Function
        If rawArg.Cells.CountLarge <> 1 Then Exit Function
        value = rawArg.Value2
    Else
        value = rawArg
    End If
    If VarType(value) = vbBoolean Then
        outValue = CBool(value)
        ResolveBooleanOption = True
    End If
    Exit Function
Invalid:
    number = Err.Number: source = Err.Source: description = Err.Description
    If number = 18 Then Err.Raise number, source, description
    PQRecordFailure "INVALID_OPTION", "Specify True or False for the display option.", "VALIDATE_OPTIONS", number, source, description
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
    PQRecordFailure outCode, outMsg, "VALIDATE_PATH", number, source, description
End Function

Private Function IsWorksheetFormulaCall() As Boolean
    IsWorksheetFormulaCall = (TypeName(Application.Caller) = "Range")
End Function
Private Function HasOtherVisibleSheet(ByVal wb As Workbook) As Boolean
    Dim sh As Object
    For Each sh In wb.Sheets
        If sh.Visible = xlSheetVisible Then
            If StrComp(CStr(sh.Name), SHEET_NAME_TEXT, vbTextCompare) <> 0 And _
               StrComp(CStr(sh.Name), SHEET_NAME_LAYOUT, vbTextCompare) <> 0 Then
                HasOtherVisibleSheet = True
                Exit Function
            End If
        End If
    Next sh
End Function

Private Function GetFso() As Object
    Set GetFso = CreateObject("Scripting.FileSystemObject")
End Function

Private Function RangeTo2DArray(ByVal rng As Range) As Variant
    Dim arr() As Variant
    If rng Is Nothing Then
        RangeTo2DArray = Empty
    ElseIf rng.Cells.CountLarge = 1 Then
        ReDim arr(1 To 1, 1 To 1)
        arr(1, 1) = rng.Value2
        RangeTo2DArray = arr
    Else
        RangeTo2DArray = rng.Value2
    End If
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
    ByVal includeTables As Boolean, _
    ByVal maxRows As Long, ByVal maxCols As Long, ByVal maxCells As Double) As String

    Dim escapedPath As String
    Dim pdfCall As String
    Dim filterStep As String
    Dim m As String

    escapedPath = Replace$(pdfPath, "#(", "#(#)(")
    escapedPath = Replace$(escapedPath, """", """""")
    If useImpl13 Then
        pdfCall = "Pdf.Tables(File.Contents(""" & escapedPath & """), [Implementation=""1.3""])"
    Else
        pdfCall = "Pdf.Tables(File.Contents(""" & escapedPath & """))"
    End If
    If includeTables Then
        filterStep = "Table.SelectRows(RawCols, each [Kind] = ""Page"" or [Kind] = ""Table"")"
    Else
        filterStep = "Table.SelectRows(RawCols, each [Kind] = ""Page"")"
    End If

    m = "let" & vbCrLf
    m = m & "    Source = " & pdfCall & "," & vbCrLf
    m = m & "    RawCols = Table.SelectColumns(Source, {""Id"", ""Name"", ""Kind"", ""Data""}, MissingField.UseNull)," & vbCrLf
    m = m & "    SelectedRows = " & filterStep & "," & vbCrLf
    m = m & "    MaxRows = " & CStr(maxRows) & "," & vbCrLf
    m = m & "    MaxColumns = " & CStr(maxCols) & "," & vbCrLf
    m = m & "    MaxCells = " & Trim$(Str$(maxCells)) & "," & vbCrLf
    m = m & "    MaxTextUnits = " & CStr(MAX_PQ_TEXT_CHARS) & "," & vbCrLf
    m = m & "    MaxCellUnits = " & CStr(EXCEL_MAX_CELL_CHARS) & "," & vbCrLf
    m = m & "    Reject = (code as text, detail as text) => error Error.Record(code, ""PDFPQ:"" & code & "": "" & detail, null)," & vbCrLf
    m = m & "    CellText = (v as any) as text => try (if v = null then """" else Text.From(v)) otherwise Reject(""INVALID_PQ_DATA"", ""PDF cell contains an unreadable value"")," & vbCrLf
    If PQ_USE_TEXT_LENGTH Then
        ' Preserve the UTF-16 unit count. Use the previous method when supplementary characters count as one character.
        m = m & "    UnitLength = if (try Text.Length(Character.FromNumber(128512)) otherwise 0) = 2 then Text.Length" & vbCrLf
        m = m & "        else ((s as text) as number => Binary.Length(Text.ToBinary(s, TextEncoding.Unicode, false)) / 2)," & vbCrLf
    Else
        m = m & "    UnitLength = (s as text) as number => Binary.Length(Text.ToBinary(s, TextEncoding.Unicode, false)) / 2," & vbCrLf
    End If
    m = m & "    Normalize = (item as record) as record =>" & vbCrLf
    m = m & "        let" & vbCrLf
    m = m & "            kind = Text.From(item[Kind])," & vbCrLf
    m = m & "            originalId = try CellText(item[Id]) otherwise Reject(""INVALID_PQ_DATA"", ""PDF item Id contains an unreadable value"")," & vbCrLf
    m = m & "            itemName = try CellText(item[Name]) otherwise Reject(""INVALID_PQ_DATA"", ""PDF item Name contains an unreadable value"")," & vbCrLf
    m = m & "            itemId = if originalId <> """" then originalId else if itemName <> """" then itemName else Reject(""INVALID_PQ_SCHEMA"", ""Missing PDF item identity"")," & vbCrLf
    m = m & "            sourceTable = if (try Value.Is(item[Data], type table) otherwise false) then item[Data] else Reject(""INVALID_PQ_SCHEMA"", ""PDF Data is not a table"")," & vbCrLf
    m = m & "            width = Int64.From(Table.ColumnCount(sourceTable))," & vbCrLf
    m = m & "            rawRows = List.Buffer(List.FirstN(Table.ToRows(sourceTable), MaxRows + 1))," & vbCrLf
    m = m & "            count = List.Count(rawRows)," & vbCrLf
    m = m & "            outputCount = if count = 0 then 1 else count," & vbCrLf
    m = m & "            colIdx = if width = 0 then {} else List.Buffer({0 .. width - 1})," & vbCrLf
    m = m & "            rows = List.Buffer(List.Transform(rawRows, (row) => List.Buffer(List.Transform(colIdx, (i) => try CellText(row{i}) otherwise Reject(""INVALID_PQ_DATA"", ""PDF cell contains an unreadable value"")))))," & vbCrLf
    m = m & "            hasCells = width > 0 and count > 0," & vbCrLf
    m = m & "            rowLens = if hasCells then List.Buffer(List.Transform(rows, (row) => List.Buffer(List.Transform(row, UnitLength)))) else {}," & vbCrLf
    m = m & "            idLen = UnitLength(itemId)," & vbCrLf
    m = m & "            nameLen = UnitLength(itemName)," & vbCrLf
    m = m & "            maxCellLen = if hasCells then List.Max(List.Transform(rowLens, List.Max)) else 0," & vbCrLf
    m = m & "            tooLong = idLen > MaxCellUnits or nameLen > MaxCellUnits or maxCellLen > MaxCellUnits," & vbCrLf
    m = m & "            textUnits = (idLen + nameLen) * outputCount +" & vbCrLf
    m = m & "                (if hasCells then List.Sum(List.Transform(rowLens, List.Sum)) else 0)" & vbCrLf
    m = m & "        in" & vbCrLf
    m = m & "            [Kind = kind, Id = itemId, Name = itemName, Width = width, OutputCount = outputCount, Rows = rows, TooLong = tooLong, TextUnits = textUnits]," & vbCrLf
    m = m & "    Items = List.Buffer(List.Transform(Table.ToRecords(SelectedRows), Normalize))," & vbCrLf
    m = m & "    MaxWidth = if List.IsEmpty(Items) then 0 else List.Max(List.Transform(Items, each [Width]))," & vbCrLf
    m = m & "    OutputCount = if List.IsEmpty(Items) then 0 else List.Sum(List.Transform(Items, each [OutputCount]))," & vbCrLf
    m = m & "    ShapeChecked = if MaxWidth > MaxColumns or OutputCount > MaxRows or OutputCount * (MaxWidth + 4) > MaxCells then" & vbCrLf
    m = m & "        Reject(""PDF_TOO_LARGE"", ""PDF extraction exceeds the configured row, column or cell limit"") else Items," & vbCrLf
    m = m & "    TextChecked = if List.AnyTrue(List.Transform(ShapeChecked, each [TooLong])) then" & vbCrLf
    m = m & "        Reject(""CELL_TEXT_TOO_LONG"", ""A PDF cell exceeds the Excel transfer limit; no text was truncated"") else ShapeChecked," & vbCrLf
    m = m & "    TextUnits = List.Sum({0} & List.Transform(TextChecked, each [TextUnits]))," & vbCrLf
    m = m & "    SizeChecked = if TextUnits > MaxTextUnits then Reject(""PDF_TOO_LARGE"", ""PDF extraction exceeds the configured text limit"") else TextChecked," & vbCrLf
    m = m & "    DataNames = if MaxWidth = 0 then {} else List.Transform({1..MaxWidth}, each ""Column"" & Number.ToText(_, ""0"", ""en-US""))," & vbCrLf
    m = m & "    ColumnNames = {""__PQ_Kind"", ""__PQ_Id"", ""__PQ_Name"", ""__PQ_Width""} & DataNames," & vbCrLf
    m = m & "    Prefix = (s as text) as text => if s = """" then """" else ""|"" & s," & vbCrLf
    m = m & "    OutputRows = List.Combine(List.Transform(SizeChecked, (item) =>" & vbCrLf
    m = m & "        let" & vbCrLf
    m = m & "            rows = if List.IsEmpty(item[Rows]) then {List.Repeat({""""}, item[Width])} else item[Rows]," & vbCrLf
    m = m & "            head = {item[Kind], Prefix(item[Id]), Prefix(item[Name]), item[Width]}," & vbCrLf
    m = m & "            pad = List.Repeat({""""}, MaxWidth - item[Width])" & vbCrLf
    m = m & "        in" & vbCrLf
    m = m & "            List.Transform(rows, (row) => head & List.Transform(row, Prefix) & pad)))," & vbCrLf
    m = m & "    TypePairs = {{""__PQ_Kind"", type text}, {""__PQ_Id"", type text}, {""__PQ_Name"", type text}, {""__PQ_Width"", Int64.Type}} & List.Transform(DataNames, each {_, type text})," & vbCrLf
    m = m & "    EmptyTyped = Table.TransformColumnTypes(#table(ColumnNames, {}), TypePairs)," & vbCrLf
    m = m & "    Typed = #table(Value.Type(EmptyTyped), OutputRows)" & vbCrLf
    m = m & "in" & vbCrLf
    m = m & "    Typed" & vbCrLf

    BuildPdfMCode = m
End Function

' ==============================================================================
' Assemble the validated transfer array; return only completed results to the caller.
' Tables remains a Collection of two-dimensional arrays; TableInfo contains corresponding metadata.
' RawRows starts with the page number. Retain empty pages and trailing empty table columns.
' ==============================================================================
Private Sub ParsePowerQueryData( _
    ByRef rawPqData As Variant, ByRef result As Object, _
    ByVal maxRows As Long, ByVal maxCols As Long, ByVal maxCells As Double, _
    Optional ByVal buildFullText As Boolean = True)
    Dim totalRows As Long
    Dim totalCols As Long
    Dim dataColCount As Long
    Dim r As Long
    Dim c As Long
    Dim rowIdx As Long
    Dim outRow As Long
    Dim itemWidth As Long
    Dim maxPageWidth As Long
    Dim kindStr As String
    Dim idStr As String
    Dim nameStr As String
    Dim cellText As String
    Dim textUnits As Double
    Dim pageNo As Long
    Dim pageIds As Object
    Dim usedPageNos As Object
    Dim nextUnusedPageNo As Long
    Dim pageWidths As Object
    Dim pageNames As Object
    Dim pageRows() As Long
    Dim pageRowCount As Long
    Dim tableGroups As Object
    Dim tableWidths As Object
    Dim tableNames As Object
    Dim tableHasText As Object
    Dim tableOrder As Collection
    Dim tableRows As Collection
    Dim tablesCol As Collection
    Dim tableInfoCol As Collection
    Dim tableMeta As Object
    Dim tableId As Variant
    Dim itemRow As Variant
    Dim tableData As Variant
    Dim rawRows As Variant
    Dim textLines() As String
    Dim lineParts() As String
    Dim lineCount As Long
    Dim partCount As Long
    Dim previousPageId As String
    Dim parsedText As String
    Dim anyPageText As Boolean, needText As Boolean

    If IsEmpty(rawPqData) Then
        FailResult result, "NO_TEXT_EXTRACTED", "No text or tables could be extracted from the PDF. It may be image-only or empty."
        Exit Sub
    End If
    If Not PqGetDataBounds(rawPqData, totalRows, totalCols) Then
        RaiseReaderError "INVALID_PQ_SCHEMA", "The Power Query transfer result is not a two-dimensional array."
    End If
    If totalRows < 1 Or totalCols < 4 Then
        RaiseReaderError "INVALID_PQ_SCHEMA", "Required Power Query transfer columns are missing."
    End If
    dataColCount = totalCols - 4
    If totalRows > maxRows Or dataColCount > maxCols Or _
       CDbl(totalRows) * CDbl(totalCols) > maxCells Then
        RaiseReaderError "PDF_TOO_LARGE", "The extracted PDF data exceeds the row, column or cell limit."
    End If

    Set pageIds = CreateObject("Scripting.Dictionary")
    Set usedPageNos = CreateObject("Scripting.Dictionary")
    nextUnusedPageNo = 1
    Set pageWidths = CreateObject("Scripting.Dictionary")
    Set pageNames = CreateObject("Scripting.Dictionary")
    Set tableGroups = CreateObject("Scripting.Dictionary")
    Set tableWidths = CreateObject("Scripting.Dictionary")
    Set tableNames = CreateObject("Scripting.Dictionary")
    Set tableHasText = CreateObject("Scripting.Dictionary")
    Set tableOrder = New Collection
    Set tablesCol = New Collection
    Set tableInfoCol = New Collection
    ReDim pageRows(1 To totalRows)

    ' Validate all rows first. Do not replace cell errors, converted types or missing columns with blanks.
    For r = 1 To totalRows
        If (r And &HFF&) = 0 Then PQCheckCancel
        If VarType(rawPqData(r, 1)) <> vbString Then
            RaiseReaderError "INVALID_PQ_SCHEMA", "The PDF item kind is not a string."
        End If
        kindStr = CStr(rawPqData(r, 1))
        If kindStr <> "Page" And kindStr <> "Table" Then
            RaiseReaderError "INVALID_PQ_SCHEMA", "The PDF item kind is neither Page nor Table."
        End If
        idStr = PqReadCell(rawPqData(r, 2))
        rawPqData(r, 2) = idStr
        nameStr = PqReadCell(rawPqData(r, 3))
        If Len(idStr) = 0 Then
            RaiseReaderError "INVALID_PQ_SCHEMA", "The PDF item identifier is empty."
        End If
        itemWidth = PqReadWidth(rawPqData(r, 4), dataColCount)
        textUnits = textUnits + Len(idStr) + Len(nameStr)

        If kindStr = "Page" Then
            If pageIds.Exists(idStr) Then
                If CLng(pageWidths(idStr)) <> itemWidth Or CStr(pageNames(idStr)) <> nameStr Then
                    RaiseReaderError "INVALID_PQ_SCHEMA", "Items with the same page identifier have different column counts or names."
                End If
            Else
                pageNo = ParsePageNumber(idStr, pageIds.Count + 1)
                If pageNo < 1 Or usedPageNos.Exists(CStr(pageNo)) Then
                    pageNo = nextUnusedPageNo
                End If
                usedPageNos.Add CStr(pageNo), True
                Do While usedPageNos.Exists(CStr(nextUnusedPageNo))
                    nextUnusedPageNo = nextUnusedPageNo + 1
                Loop
                pageIds.Add idStr, pageNo
                pageWidths.Add idStr, itemWidth
                pageNames.Add idStr, nameStr
            End If
            If itemWidth > maxPageWidth Then maxPageWidth = itemWidth
            pageRowCount = pageRowCount + 1
            pageRows(pageRowCount) = r
            needText = Not anyPageText
        Else
            If tableGroups.Exists(idStr) Then
                If CLng(tableWidths(idStr)) <> itemWidth Or CStr(tableNames(idStr)) <> nameStr Then
                    RaiseReaderError "INVALID_PQ_SCHEMA", "Items with the same table identifier have different column counts or names."
                End If
            Else
                Set tableRows = New Collection
                tableGroups.Add idStr, tableRows
                tableWidths.Add idStr, itemWidth
                tableNames.Add idStr, nameStr
                tableHasText.Add idStr, False
                tableOrder.Add idStr
            End If
            tableGroups(idStr).Add r
            needText = Not CBool(tableHasText(idStr))
        End If

        For c = 1 To dataColCount
            cellText = PqReadCell(rawPqData(r, 4 + c))
            rawPqData(r, 4 + c) = cellText
            If c > itemWidth And Len(cellText) > 0 Then
                RaiseReaderError "INVALID_PQ_SCHEMA", "PDF data exists outside the declared column count."
            End If
            textUnits = textUnits + Len(cellText)
            If needText Then
                If PqHasText(cellText) Then
                    If kindStr = "Page" Then anyPageText = True Else tableHasText(idStr) = True
                    needText = False
                End If
            End If
        Next c
        If textUnits > CDbl(MAX_PQ_TEXT_CHARS) Then
            RaiseReaderError "PDF_TOO_LARGE", "The extracted PDF text exceeds the character limit."
        End If
    Next r

    ' Build arrays with each table's original column count; retain trailing blank columns.
    For Each tableId In tableOrder
        PQCheckCancel
        idStr = CStr(tableId)
        If CBool(tableHasText(idStr)) Then
            Set tableRows = tableGroups(idStr)
            itemWidth = CLng(tableWidths(idStr))
            If itemWidth < 1 Then
                RaiseReaderError "INVALID_PQ_SCHEMA", "A table with no columns contains text."
            End If
            ReDim tableData(1 To tableRows.Count, 1 To itemWidth)
            outRow = 0
            For Each itemRow In tableRows
                outRow = outRow + 1
                If (outRow And &HFF&) = 0 Then PQCheckCancel
                rowIdx = CLng(itemRow)
                For c = 1 To itemWidth
                    tableData(outRow, c) = rawPqData(rowIdx, 4 + c)
                Next c
            Next itemRow
            tablesCol.Add tableData
            Set tableMeta = CreateObject("Scripting.Dictionary")
            tableMeta("Id") = idStr
            tableMeta("Name") = CStr(tableNames(idStr))
            tableMeta("RowCount") = tableRows.Count
            tableMeta("ColumnCount") = itemWidth
            tableInfoCol.Add tableMeta
        End If
    Next tableId

    If pageRowCount > 0 Then
        ReDim rawRows(1 To pageRowCount, 1 To (1 + maxPageWidth))
        If buildFullText Then
            ReDim textLines(1 To pageRowCount * 2)
            If maxPageWidth > 0 Then ReDim lineParts(1 To maxPageWidth)
        End If
        For outRow = 1 To pageRowCount
            If (outRow And &HFF&) = 0 Then PQCheckCancel
            rowIdx = pageRows(outRow)
            idStr = CStr(rawPqData(rowIdx, 2))
            rawRows(outRow, 1) = CLng(pageIds(idStr))
            If buildFullText Then
                If outRow > 1 And idStr <> previousPageId Then
                    lineCount = lineCount + 1
                    textLines(lineCount) = ""
                End If
                previousPageId = idStr
                partCount = 0
            End If
            For c = 1 To maxPageWidth
                cellText = CStr(rawPqData(rowIdx, 4 + c))
                rawRows(outRow, 1 + c) = cellText
                If buildFullText Then
                    If PqHasText(cellText) Then
                        partCount = partCount + 1
                        lineParts(partCount) = cellText
                    End If
                End If
            Next c
            If partCount > 0 Then
                lineCount = lineCount + 1
                textLines(lineCount) = JoinStringSlice(lineParts, partCount, COLUMN_JOIN_DELIMITER)
            End If
        Next outRow
        If lineCount > 0 Then
            ReDim Preserve textLines(1 To lineCount)
            parsedText = Join(textLines, vbCrLf)
        End If
    End If

    Erase rawPqData
    If Not anyPageText And tablesCol.Count = 0 Then
        FailResult result, "NO_TEXT_EXTRACTED", "No text or tables could be extracted from the PDF. It may be image-only or empty."
        Exit Sub
    End If

    ' Publish the result only after all preceding steps succeed.
    Set result("Tables") = tablesCol
    Set result("TableInfo") = tableInfoCol
    result("RawRows") = rawRows
    result("Text") = parsedText
    result("PageCount") = pageIds.Count
    result("Success") = True
    result("ErrorCode") = ""
    result("ErrorMessage") = ""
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

Private Function PqHasText(ByRef s As String) As Boolean
    Dim i As Long, n As Long, charCode As Long
    n = Len(s)
    If n = 0 Then Exit Function
    i = 1: charCode = AscW(s)
    Do
        Select Case charCode
            Case 9 To 13, 32, 160, 12288
                i = i + 1
                If i > n Then Exit Function
                charCode = AscW(Mid$(s, i, 1))
            Case Else
                PqHasText = True
                Exit Function
        End Select
    Loop
End Function
' Output owns the A1-based rectangle recorded by the PQP1 tag, including headings.
' Snapshots keep prior values, number formats, merges, dimensions and ownership. Formulas are backed up as values.
Private Function ValidateTargetWorkbookForWrite( _
    ByVal wb As Workbook, ByVal showText As Boolean, ByVal showLayout As Boolean, _
    ByRef outCode As String, ByRef outMsg As String) As Boolean

    Dim ws As Worksheet, name As Variant, role As String, last As Long, cols As Long
    Dim number As Long, source As String, description As String
    On Error GoTo Failed
    outCode = "": outMsg = ""
    If Not wb Is ThisWorkbook Then RaiseReaderError "INVALID_WORKBOOK", "Output is restricted to the workbook containing this library."
    If wb.IsAddin Then RaiseReaderError "INVALID_WORKBOOK", "Import this module into a standard macro-enabled workbook."
    If wb.MultiUserEditing Then RaiseReaderError "INVALID_WORKBOOK", "This operation is unavailable while legacy shared-workbook change tracking is enabled."
    If wb.ProtectStructure Then RaiseReaderError "WORKBOOK_PROTECTED", "The workbook structure is protected. Remove the protection before trying again."
    For Each name In Array(SHEET_NAME_TEXT, SHEET_NAME_LAYOUT)
        Set ws = PQFindWorksheet(wb, CStr(name))
        If Not ws Is Nothing Then
            If CStr(name) = SHEET_NAME_TEXT Then role = "TEXT" Else role = "LAYOUT"
            PQReadOutputExtent ws, role, last, cols
            If ws.ProtectContents Or ws.ProtectDrawingObjects Or ws.ProtectScenarios Then RaiseReaderError "SHEET_PROTECTED", "Unprotect the output sheet: " & ws.Name
        End If
    Next
    If Not showText And Not showLayout Then
        If Not HasOtherVisibleSheet(wb) Then RaiseReaderError "NO_VISIBLE_SHEET", "At least one other sheet must remain visible to hide both result sheets."
    End If
    ValidateTargetWorkbookForWrite = True
    Exit Function
Failed:
    number = Err.Number: source = Err.Source: description = Err.Description
    outCode = PQOutputErrorCode(number, source): outMsg = description
    PQRecordFailure outCode, outMsg, "OUTPUT_PREFLIGHT", number, source, description
End Function

Private Sub WriteResultToWorkbook( _
    ByVal targetWb As Workbook, ByVal result As Object, _
    ByVal showText As Boolean, ByVal showLayout As Boolean)

    Dim plan As Object, snapshots As Collection, snap As Object
    Dim backup As Workbook, wsText As Worksheet, wsLayout As Worksheet
    Dim code As String, message As String, recovery As String
    Dim number As Long, source As String, description As String
    Dim critical As Boolean, changed As Boolean, rollbackFailed As Boolean
    Dim i As Long, closed As Boolean, t As Double
    On Error GoTo Failed
    mCommitState = "UNTOUCHED"
    If PQ_DEBUG_TIMING Then t = NowMs()
    Set plan = PQBuildOutputPlan(result)
    PQTimerLog "PQBuildOutputPlan", t
    PQCheckCancel
    ' Staging may yield. Re-read ownership, the expansion ranges and protection before committing.
    If Not ValidateTargetWorkbookForWrite(targetWb, showText, showLayout, code, message) Then RaiseReaderError code, message
    Set snapshots = New Collection
    snapshots.Add PQOutputSnapshot(targetWb, SHEET_NAME_TEXT, "TEXT", CLng(plan("TextLast")), 4)
    snapshots.Add PQOutputSnapshot(targetWb, SHEET_NAME_LAYOUT, "LAYOUT", CLng(plan("LayoutLast")), CLng(plan("LayoutCols")))
    For Each snap In snapshots
        PQPreflightOutput targetWb, snap
    Next
    ' No yield occurs after this point until writing, rollback, and backup cleanup finish.
    critical = True
    PQBeginCritical
    If PQ_DEBUG_TIMING Then t = NowMs()
    For Each snap In snapshots
        PQCaptureOutput snap, backup
    Next
    PQTimerLog "PQCaptureOutput", t
    PQSetStage "WRITE_OUTPUT"
    If PQ_DEBUG_TIMING Then t = NowMs()
    For Each snap In snapshots
        PQPublishBody targetWb, snap, plan
    Next
    PQTimerLog "PQPublishBody", t
    Set wsText = snapshots(1)("Sheet")
    Set wsLayout = snapshots(2)("Sheet")
    If PQ_DEBUG_TIMING Then t = NowMs()
    PQVerifyPlannedOutput wsText, plan, False
    PQVerifyPlannedOutput wsLayout, plan, True
    PQTimerLog "VerifyPublished", t
    mCommitState = "PUBLISHED"
    ' Apply cosmetic styles on the actual sheet so AutoFit uses its own font metrics and visible columns.
    If PQ_DEBUG_TIMING Then t = NowMs()
    PQStyleOutput wsText, plan, False
    PQTimerLog "StyleText", t
    If PQ_DEBUG_TIMING Then t = NowMs()
    PQStyleOutput wsLayout, plan, True
    PQTimerLog "StyleLayout", t
    PQApplyOutputVisibility wsText, wsLayout, showText, showLayout
    If CBool(snapshots(1)("Created")) Then PQConfigureOutputView wsText
    If CBool(snapshots(2)("Created")) Then PQConfigureOutputView wsLayout
    GoTo Cleanup
Failed:
    number = Err.Number: source = Err.Source: description = Err.Description
    PQRecordFailure PQOutputErrorCode(number, source), description, "OUTPUT", number, source, description
    Resume Rollback
Rollback:
    On Error GoTo RecoveryFailed
    If Not snapshots Is Nothing Then
        For i = snapshots.Count To 1 Step -1
            Set snap = snapshots(i)
            If CBool(snap("Changed")) Or CBool(snap("Created")) Then
                changed = True
                If Not PQRestoreOutput(snap, targetWb) Then rollbackFailed = True
            End If
        Next
    End If
    If rollbackFailed Then
        mCommitState = "ROLLBACK_FAILED"
        recovery = "The previous output values could not be restored. Do not overwrite this workbook; check the remaining output and the backup values."
        If Not backup Is Nothing Then
            recovery = recovery & vbCrLf & "Backup workbook: " & backup.Name
        End If
        PQBlockOutput recovery
    ElseIf changed Then
        mCommitState = "ROLLED_BACK"
    End If
    GoTo Cleanup
RecoveryFailed:
    rollbackFailed = True: mCommitState = "ROLLBACK_FAILED"
    PQRecordFailure "OUTPUT_ROLLBACK_FAILED", Err.Description, "ROLLBACK", Err.Number, Err.Source, Err.Description, 3, "WORKBOOK"
    PQBlockOutput "Output recovery could not be completed. Do not overwrite this workbook; inspect the remaining backup workbook and output values."
    Resume Cleanup
Cleanup:
    On Error GoTo 0
    If Not rollbackFailed Then
        closed = PQCloseOwnedWorkbook(backup, "output value backup workbook")
    End If
    If critical Then PQEndCritical
    If number <> 0 Then Err.Raise number, source, description
End Sub

Private Function PQOutputSnapshot( _
    ByVal wb As Workbook, ByVal name As String, ByVal role As String, _
    ByVal newLast As Long, ByVal newCols As Long) As Object

    Dim snap As Object, ws As Worksheet, last As Long, cols As Long
    Set snap = CreateObject("Scripting.Dictionary")
    Set ws = PQFindWorksheet(wb, name)
    Set snap("Sheet") = ws
    snap("Name") = name: snap("Role") = role
    snap("NewLast") = newLast: snap("NewCols") = newCols
    snap("Changed") = False: snap("Created") = False
    snap("OldLast") = 0&: snap("OldCols") = 0&
    snap("OldTag") = ""
    If Not ws Is Nothing Then
        PQReadOutputExtent ws, role, last, cols
        snap("OldLast") = last: snap("OldCols") = cols
        snap("OldTag") = PQGetOutputTag(ws)
    End If
    Set PQOutputSnapshot = snap
End Function

Private Sub PQPreflightOutput(ByVal wb As Workbook, ByVal snap As Object)
    Dim ws As Worksheet, oldLast As Long, oldCols As Long, newLast As Long, newCols As Long
    Dim area As Range, owned As Range, obj As Object, limitSheet As Worksheet
    oldLast = CLng(snap("OldLast")): oldCols = CLng(snap("OldCols"))
    newLast = CLng(snap("NewLast")): newCols = CLng(snap("NewCols"))
    PQCheckOutputSize newLast, newCols
    If wb.Worksheets.Count > 0 Then
        Set limitSheet = wb.Worksheets(1)
        If newLast > limitSheet.Rows.Count Or newCols > limitSheet.Columns.Count Then RaiseReaderError "OUTPUT_LIMIT", "The row or column limit of this workbook format has been exceeded."
    ElseIf wb.FileFormat = xlExcel8 Or wb.FileFormat = xlExcel9795 Or wb.FileFormat = xlExcel5 Then
        If newLast > 65536 Or newCols > 256 Then RaiseReaderError "OUTPUT_LIMIT", "The row or column limit of this workbook format has been exceeded."
    End If
    Set ws = snap("Sheet")
    If ws Is Nothing Then Exit Sub
    If newLast > ws.Rows.Count Or newCols > ws.Columns.Count Or oldLast > ws.Rows.Count Or oldCols > ws.Columns.Count Then RaiseReaderError "OUTPUT_LIMIT", "The row or column limit of this workbook format has been exceeded."
    For Each area In PQRangeDifference(ws, newLast, newCols, oldLast, oldCols)
        If Application.WorksheetFunction.CountA(area) <> 0 Then RaiseReaderError "OUTPUT_RANGE_CONFLICT", "The output expansion area contains values or formulas. Existing data was left unchanged: " & ws.Name
    Next
    Set owned = Application.Union(ws.Range("A1").Resize(oldLast, oldCols), ws.Range("A1").Resize(newLast, newCols))
    For Each obj In ws.ListObjects
        If Not Application.Intersect(obj.Range, owned) Is Nothing Then RaiseReaderError "SHEET_CONFLICT", "The managed output area contains an Excel table: " & ws.Name
    Next
    For Each obj In ws.PivotTables
        If Not Application.Intersect(obj.TableRange2, owned) Is Nothing Then RaiseReaderError "SHEET_CONFLICT", "The managed output area contains a PivotTable: " & ws.Name
    Next
    PQCheckOutputBoundary ws, oldLast, oldCols, newLast, newCols
End Sub

Private Function PQRangeDifference( _
    ByVal ws As Worksheet, ByVal outerLast As Long, ByVal outerCols As Long, _
    ByVal innerLast As Long, ByVal innerCols As Long) As Collection

    Dim areas As New Collection, topLast As Long
    If outerLast > innerLast Then areas.Add ws.Cells(innerLast + 1, 1).Resize(outerLast - innerLast, outerCols)
    topLast = outerLast
    If innerLast < topLast Then topLast = innerLast
    If outerCols > innerCols And topLast > 0 Then areas.Add ws.Cells(1, innerCols + 1).Resize(topLast, outerCols - innerCols)
    Set PQRangeDifference = areas
End Function

Private Sub PQCheckOutputBoundary( _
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

Private Sub PQCaptureOutput(ByVal snap As Object, ByRef backup As Workbook)
    Dim ws As Worksheet, saved As Worksheet
    Set ws = snap("Sheet")
    If ws Is Nothing Then Exit Sub
    PQCaptureDimensions ws, snap
    If backup Is Nothing Then
        Set backup = Application.Workbooks.Add(xlWBATWorksheet)
        Set saved = backup.Worksheets(1)
    Else
        Set saved = backup.Worksheets.Add(After:=backup.Worksheets(backup.Worksheets.Count))
    End If
    If backup.Date1904 <> ws.Parent.Date1904 Then backup.Date1904 = ws.Parent.Date1904
    saved.Name = CStr(snap("Name"))
    Set snap("Backup") = saved
    PQTransferSnapshot ws, saved, snap, True
    saved.CustomProperties.Add Name:="PdfReaderPQBackupTarget", Value:=ws.Parent.Name & "!" & ws.Name
    saved.CustomProperties.Add Name:="PdfReaderPQBackupTag", Value:=CStr(snap("OldTag"))
End Sub

Private Sub PQTransferSnapshot(ByVal original As Worksheet, ByVal dest As Worksheet, ByVal snap As Object, ByVal capturing As Boolean)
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
        Set areas = PQRangeDifference(original, newLast, newCols, oldLast, oldCols)
        areas.Add original.Cells(1, 1).Resize(oldLast, oldCols)
        splitAtMerges = True
    End If
    ' Direct Range.Copy is safe for plain cells. Never let it copy a worksheet object.
    plainCopy = (original.Shapes.Count = 0)
    For Each area In areas
        dest.Range(area.Address).UnMerge
    Next
    For Each area In areas
        PQSnapshotArea area, dest, splitAtMerges, plainCopy
    Next
    For Each area In areas
        PQVerifyCopiedArea area, dest.Range(area.Address), capturing
    Next
End Sub

Private Function PQRenderPlannedCells(ByVal ws As Worksheet, ByVal plan As Object, ByVal isLayout As Boolean) As Range
    Dim area As Range, row As Variant, mergedRows As Object
    If isLayout Then
        Set area = ws.Cells(1, 1).Resize(CLng(plan("LayoutLast")), CLng(plan("LayoutCols")))
        area.NumberFormat = "@": area.Value2 = plan("LayoutData")
        For Each row In Array(4, 5, 6, 8)
            ws.Cells(CLng(row), 1).Resize(1, 8).Merge
        Next
        Set mergedRows = plan("MergedRows")
        For Each row In mergedRows.Keys
            ws.Cells(CLng(row), 1).Resize(1, CLng(mergedRows(row))).Merge
        Next
    Else
        Set area = ws.Cells(1, 1).Resize(CLng(plan("TextLast")), 4)
        area.NumberFormat = "@": area.Value2 = plan("TextData")
    End If
    Set PQRenderPlannedCells = area
End Function

Private Sub PQPublishBody(ByVal wb As Workbook, ByVal snap As Object, ByVal plan As Object)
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
    Set area = PQRenderPlannedCells(ws, plan, CStr(snap("Role")) = "LAYOUT")
    If oldLast > 0 Then
        For Each area In PQRangeDifference(ws, oldLast, oldCols, newLast, newCols)
            area.Clear
        Next
    End If
    PQSetOutputTag ws, PQ_OUTPUT_TAG & "|" & CStr(snap("Role")) & "|" & CStr(newLast) & "|" & CStr(newCols)
End Sub

Private Function PQRestoreOutput(ByVal snap As Object, ByVal wb As Workbook) As Boolean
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
        PQTransferSnapshot saved, ws, snap, False
        For Each area In PQRangeDifference(ws, newLast, newCols, oldLast, oldCols)
            If Application.WorksheetFunction.CountA(area) <> 0 Then RaiseReaderError "OUTPUT_ROLLBACK_FAILED", "Clearing the new output area could not be confirmed."
        Next
        PQRestoreDimensions ws, snap
        PQSetOutputTag ws, CStr(snap("OldTag"))
    End If
    PQRestoreOutput = True
    Exit Function
Failed:
    number = Err.Number: source = Err.Source: description = Err.Description
    PQRecordFailure "OUTPUT_ROLLBACK_FAILED", "Restoring the output values could not be confirmed: " & CStr(snap("Name")), "ROLLBACK", number, source, description, 3, "WORKBOOK"
End Function

Private Sub PQProtectOutputValues(ByRef values As Variant)
    Dim r As Long, c As Long
    For r = 1 To UBound(values, 1)
        For c = 1 To UBound(values, 2)
            If VarType(values(r, c)) = vbString Then values(r, c) = FormatCellForSheet(CStr(values(r, c)))
        Next
    Next
End Sub

Private Sub PQAssertNoOutputFormula(ByVal area As Range)
    Dim flag As Variant
    flag = area.HasFormula
    If IsNull(flag) Then RaiseReaderError "OUTPUT_VERIFY_FAILED", "An output value was converted to a formula."
    If CBool(flag) Then RaiseReaderError "OUTPUT_VERIFY_FAILED", "An output value was converted to a formula."
End Sub

Private Sub PQSetPlanHeaders(ByRef data As Variant, ByVal result As Object, ByVal count As Long, ByVal isLayout As Boolean)
    Dim path As String, name As String, pos As Long
    path = CStr(result("PdfPath")): pos = InStrRev(path, "\")
    If pos > 0 Then name = Mid$(path, pos + 1) Else name = path
    data(4, 1) = name
    If isLayout Then
        data(2, 1) = "PDF Text and Table Layout " & MODULE_VERSION
        data(5, 1) = CStr(result("PageCount")) & " page(s) / " & CStr(count) & " page section(s). See PDF Text for individual text rows."
        data(6, 1) = "Shows Power Query columns and blanks by page. Original PDF borders and merged cells are not reproduced."
        data(8, 1) = "Extraction results"
    Else
        data(2, 1) = "Extracted PDF Text " & MODULE_VERSION
        data(5, 1) = CStr(result("PageCount")) & " page(s) / " & Format$(count, "#,##0") & " row(s). See PDF Layout for column positions."
        data(6, 1) = "Shows one extracted row at a time. See PDF Layout for column positions."
        data(8, 1) = "Text": data(8, 2) = "Page": data(8, 3) = "Row": data(8, 4) = "Status"
    End If
End Sub

Private Function PQNoHiddenRows(ByVal ws As Worksheet, ByVal firstRow As Long, ByVal lastRow As Long) As Boolean
    Dim visible As Range, rowCount As Long
    On Error GoTo Ambiguous
    If lastRow < firstRow Then PQNoHiddenRows = True: Exit Function
    If firstRow = lastRow Then PQNoHiddenRows = Not ws.Rows(firstRow).Hidden: Exit Function
    rowCount = lastRow - firstRow + 1
    ' A hidden column A or an indeterminate selection falls back to individual rows.
    Set visible = ws.Cells(firstRow, 1).Resize(rowCount, 1).SpecialCells(xlCellTypeVisible)
    If Not visible Is Nothing Then PQNoHiddenRows = (visible.CountLarge = rowCount)
    Exit Function
Ambiguous:
    If Err.Number = 18 Then Err.Raise Err.Number, Err.Source, Err.Description
End Function

Private Function PQUniformRowHeight(ByVal rowRange As Range, ByRef height As Double) As Boolean
    Dim value As Variant, standard As Variant
    On Error GoTo Ambiguous
    ' RowHeight alone may report the first row of a mixed-height range.
    value = rowRange.RowHeight
    If IsNull(value) Or IsEmpty(value) Then Exit Function
    standard = rowRange.UseStandardHeight
    If VarType(standard) <> vbBoolean Then Exit Function
    height = CDbl(value)
    PQUniformRowHeight = True
    Exit Function
Ambiguous:
    If Err.Number = 18 Then Err.Raise Err.Number, Err.Source, Err.Description
End Function

Private Sub PQApplyRowHeights(ByVal target As Worksheet, ByVal firstRow As Long, ByVal lastRow As Long, _
                              ByVal stage As Worksheet, ByVal fixedHeight As Double)
    Dim r As Long, runStart As Long, height As Double, runHeight As Double
    Dim allVisible As Boolean, uniform As Boolean
    If lastRow < firstRow Then Exit Sub
    allVisible = PQNoHiddenRows(target, firstRow, lastRow)
    If stage Is Nothing Then
        uniform = True: height = fixedHeight
    Else
        uniform = PQUniformRowHeight(stage.Rows(firstRow).Resize(lastRow - firstRow + 1), height)
    End If
    If allVisible And uniform Then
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
            If height >= 0# Then
                If Not stage Is Nothing Then height = CDbl(stage.Rows(r).RowHeight)
            End If
        End If
        If runStart > 0 Then
            If height <> runHeight Then
                target.Rows(runStart).Resize(r - runStart).RowHeight = runHeight
                runStart = 0
            End If
        End If
        If height >= 0# And runStart = 0 Then runStart = r: runHeight = height
        If ((r - firstRow) And &HFFF&) = 0 Then PQCheckCancel
    Next
End Sub

Private Sub PQAutoFitVisibleRows(ByVal area As Range)
    Dim ws As Worksheet, n As Long, r As Long, runStart As Long, visible As Boolean
    Set ws = area.Worksheet: n = area.Rows.Count
    If PQNoHiddenRows(ws, area.Row, area.Row + n - 1) Then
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
        If (r And &HFFF&) = 0 Then PQCheckCancel
    Next
End Sub

Private Sub PQSetMinimumHeight(ByVal ws As Worksheet, ByVal firstRow As Long, ByVal lastRow As Long, ByVal minimum As Double)
    Dim r As Long, runStart As Long, height As Double, allVisible As Boolean, raiseRow As Boolean
    Dim first As Long, last As Long, rows As Range, uniform As Boolean
    If lastRow < firstRow Then Exit Sub
    allVisible = PQNoHiddenRows(ws, firstRow, lastRow)
    If allVisible Then
        Set rows = ws.Rows(firstRow).Resize(lastRow - firstRow + 1)
        If PQUniformRowHeight(rows, height) Then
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
            uniform = PQUniformRowHeight(rows, height)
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
        If ((first - firstRow) And &HFFF&) = 0 Then PQCheckCancel
    Next first
End Sub

Private Function PQCaptureRowHeights(ByVal ws As Worksheet, ByVal firstRow As Long, ByVal lastRow As Long) As Variant
    Dim heights() As Double, r As Long, first As Long, last As Long, height As Double
    Dim allVisible As Boolean, uniform As Boolean
    ReDim heights(firstRow To lastRow)
    allVisible = PQNoHiddenRows(ws, firstRow, lastRow)
    For first = firstRow To lastRow Step 64
        last = first + 63
        If last > lastRow Then last = lastRow
        uniform = False
        If allVisible Then uniform = PQUniformRowHeight(ws.Rows(first).Resize(last - first + 1), height)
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
        If ((first - firstRow) And &HFFF&) = 0 Then PQCheckCancel
    Next first
    PQCaptureRowHeights = heights
End Function

Private Sub PQCaptureDimensions(ByVal ws As Worksheet, ByVal snap As Object)
    Dim last As Long, cols As Long, c As Long, height As Double, widths() As Double
    last = CLng(snap("NewLast")): cols = CLng(snap("NewCols"))
    If CLng(snap("OldLast")) > last Then last = CLng(snap("OldLast"))
    If CLng(snap("OldCols")) > cols Then cols = CLng(snap("OldCols"))
    snap("DimensionLast") = last
    ' Header heights vary even when the entire body has one height.
    snap("HeaderHeights") = PQCaptureRowHeights(ws, 1, PQ_OUTPUT_FIRST_ROW - 1)
    snap("UniformHeight") = -1#
    If PQNoHiddenRows(ws, PQ_OUTPUT_FIRST_ROW, last) Then
        If PQUniformRowHeight(ws.Rows(PQ_OUTPUT_FIRST_ROW).Resize(last - PQ_OUTPUT_FIRST_ROW + 1), height) Then _
            snap("UniformHeight") = height
    End If
    If CDbl(snap("UniformHeight")) < 0# Then _
        snap("Heights") = PQCaptureRowHeights(ws, PQ_OUTPUT_FIRST_ROW, last)
    ReDim widths(1 To cols)
    For c = 1 To cols
        If ws.Columns(c).Hidden Then widths(c) = -1# Else widths(c) = ws.Columns(c).ColumnWidth
    Next
    snap("ColumnWidths") = widths
End Sub

Private Sub PQRestoreRowHeights(ByVal ws As Worksheet, ByRef heights As Variant)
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
            If Abs(CDbl(ws.Rows(r).RowHeight) - height) > 0.01 Then GoTo Mismatch
        End If
    Next
    Exit Sub
Mismatch:
    RaiseReaderError "OUTPUT_ROLLBACK_FAILED", "Restoring the output values could not be confirmed: " & ws.Name
End Sub

Private Sub PQRestoreDimensions(ByVal ws As Worksheet, ByVal snap As Object)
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
    PQRestoreRowHeights ws, heights
    If height < 0# Then
        heights = snap("Heights")
        PQRestoreRowHeights ws, heights
    Else
        Set body = ws.Rows(PQ_OUTPUT_FIRST_ROW).Resize(last - PQ_OUTPUT_FIRST_ROW + 1)
        ' A uniform snapshot was recorded only when *all* these rows were visible.
        If Not PQNoHiddenRows(ws, PQ_OUTPUT_FIRST_ROW, last) Then
            For r = PQ_OUTPUT_FIRST_ROW To last
                If ws.Rows(r).Hidden Then ws.Rows(r).Hidden = False
            Next
        End If
        PQApplyRowHeights ws, PQ_OUTPUT_FIRST_ROW, last, Nothing, height
        If PQNoHiddenRows(ws, PQ_OUTPUT_FIRST_ROW, last) And PQUniformRowHeight(body, actual) Then
            If Abs(actual - height) > 0.01 Then GoTo Mismatch
        Else
            For r = PQ_OUTPUT_FIRST_ROW To last
                If ws.Rows(r).Hidden Then GoTo Mismatch
                If Abs(CDbl(ws.Rows(r).RowHeight) - height) > 0.01 Then GoTo Mismatch
            Next
        End If
    End If
    Exit Sub
Mismatch:
    RaiseReaderError "OUTPUT_ROLLBACK_FAILED", "Restoring the output values could not be confirmed: " & ws.Name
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

Private Sub PQStyleOutput(ByVal ws As Worksheet, ByVal plan As Object, ByVal isLayout As Boolean)
    Dim last As Long, cols As Long, area As Range, widths As Variant
    Dim key As Variant, row As Variant, block As Variant, c As Long, i As Long
    Dim bodyRanges As Collection, pageHeaders As Collection, batch As Range, allVisible As Boolean
    On Error GoTo Failed
    If isLayout Then
        last = CLng(plan("LayoutLast")): cols = CLng(plan("LayoutCols"))
    Else
        last = CLng(plan("TextLast")): cols = 4
    End If
    Set area = ws.Range("A1").Resize(last, cols)
    With area
        With .Font
            .Name = "Yu Gothic UI": .Size = 10: .Bold = False: .Color = RGB(32, 44, 64)
        End With
        .Interior.Pattern = xlNone
        .Borders.LineStyle = xlNone: .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlTop: .WrapText = False
    End With
    PQApplyRowHeights ws, 1, last, Nothing, 18#
    ws.Tab.Color = RGB(52, 70, 99)
    With ws.Range("A2")
        .Font.Size = 16: .Font.Bold = True: .Font.Color = RGB(38, 54, 80)
    End With
    If Not ws.Rows(2).Hidden Then ws.Rows(2).RowHeight = 32
    With ws.Range("A3").Resize(1, IIf(isLayout, 8, 4)).Borders(xlEdgeBottom)
        .LineStyle = xlContinuous: .Weight = xlThin: .Color = RGB(201, 210, 224)
    End With
    ws.Range("A6").Font.Color = RGB(89, 103, 122)
    If isLayout Then
        widths = plan("Widths")
        For c = 1 To cols
            If Not ws.Columns(c).Hidden Then ws.Columns(c).ColumnWidth = CDbl(widths(c))
        Next
        ws.Range("A4:H6").WrapText = True
        PQApplyRowHeights ws, 4, 6, Nothing, 34#
        ws.Range("A9").Resize(last - 8, cols).WrapText = True
        Set bodyRanges = plan("BodyRanges")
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
        PQAutoFitVisibleRows ws.Range("A9").Resize(last - 8, cols)
        PQSetMinimumHeight ws, PQ_OUTPUT_FIRST_ROW, last, 18#
        For Each key In plan("MergedRows").Keys
            With ws.Rows(CLng(key))
                If Not .Hidden Then
                    If .RowHeight < 24 Then .RowHeight = 24
                End If
            End With
        Next
        Set pageHeaders = plan("PageHeaders")
        allVisible = PQNoHiddenRows(ws, PQ_OUTPUT_FIRST_ROW, last)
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
    Else
        ws.Range("B9").Resize(last - 8, 2).NumberFormat = "0"
        widths = Array(90#, 9#, 10#, 14#)
        For c = 1 To 4
            If Not ws.Columns(c).Hidden Then ws.Columns(c).ColumnWidth = CDbl(widths(c - 1))
        Next
        ws.Range("A8:D8").HorizontalAlignment = xlCenter
    End If
    With ws.Range("A8").Resize(1, IIf(isLayout, 8, 4))
        .Interior.Color = RGB(52, 70, 99): .Font.Color = RGB(255, 255, 255)
        .Font.Bold = True: .VerticalAlignment = xlCenter
        If Not ws.Rows(8).Hidden Then .RowHeight = 26
    End With
    Exit Sub
Failed:
    PQWarn "Some output formatting could not be applied: " & ws.Name & " / " & Err.Description
End Sub

Private Sub PQApplyOutputVisibility(ByVal wsText As Worksheet, ByVal wsLayout As Worksheet, ByVal showText As Boolean, ByVal showLayout As Boolean)
    If showText Then PQSetOutputVisibility wsText, xlSheetVisible
    If showLayout Then PQSetOutputVisibility wsLayout, xlSheetVisible
    If Not showText Then PQSetOutputVisibility wsText, xlSheetHidden
    If Not showLayout Then PQSetOutputVisibility wsLayout, xlSheetHidden
End Sub

Private Sub PQSetOutputVisibility(ByVal ws As Worksheet, ByVal value As XlSheetVisibility)
    On Error GoTo Failed
    ws.Visible = value
    If ws.Visible <> value Then RaiseReaderError "OUTPUT_VERIFY_FAILED", "Could not verify the visibility of the result sheets."
    Exit Sub
Failed:
    PQWarn "The output sheet visibility could not be changed: " & ws.Name & " / " & Err.Description
End Sub

Private Sub PQConfigureOutputView(ByVal ws As Worksheet)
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
    PQWarn "Some output view settings could not be applied: " & ws.Name & " / " & Err.Description
End Sub

Private Function PQFindWorksheet(ByVal wb As Workbook, ByVal name As String) As Worksheet
    Dim sh As Object
    For Each sh In wb.Sheets
        If StrComp(CStr(sh.Name), name, vbTextCompare) = 0 Then
            If TypeName(sh) <> "Worksheet" Then RaiseReaderError "SHEET_TYPE_CONFLICT", "A non-worksheet sheet has the same name as an output sheet: " & name
            Set PQFindWorksheet = sh
            Exit Function
        End If
    Next
End Function


Private Function PQBuildOutputPlan(ByVal result As Object) As Object
    Dim raw As Variant, textData As Variant, layoutData As Variant, plan As Object
    Dim hasText As Object, mergedRows As Object, pageHeaders As Collection
    Dim bodyRanges As Collection, widths() As Double
    Dim parts() As String, r As Long, c As Long, n As Long, dataCols As Long
    Dim page As Long, priorPage As Long, groups As Long, outRow As Long, pageLine As Long
    Dim w As Double
    Dim groupStart As Long, partCount As Long, s As String, rowText As String, cols As Long, last As Long
    raw = result("RawRows")
    If IsEmpty(raw) Then RaiseReaderError "NO_PAGE_DATA", "No page-level text data is available for worksheet output."
    n = UBound(raw, 1): dataCols = UBound(raw, 2) - 1
    If n < 1 Or n > PQ_OUTPUT_MAX_ROWS - 8 Or dataCols < 1 Or dataCols > PQ_OUTPUT_MAX_COLS Then RaiseReaderError "OUTPUT_LIMIT", "The result exceeds the worksheet output row or column limit."
    cols = dataCols
    If cols < 8 Then cols = 8
    Set hasText = CreateObject("Scripting.Dictionary")
    Set mergedRows = CreateObject("Scripting.Dictionary")
    Set pageHeaders = New Collection: Set bodyRanges = New Collection
    priorPage = -1
    For r = 1 To n
        page = CLng(raw(r, 1))
        If page <= 0 Then RaiseReaderError "INVALID_RESULT", "The page number is invalid."
        If page <> priorPage Then groups = groups + 1
        priorPage = page
        If Not hasText.Exists(page) Then hasText.Add page, False
        If Not CBool(hasText(page)) Then
            For c = 1 To dataCols
                s = SafeStr(raw(r, c + 1))
                If PqHasText(s) Then
                    hasText(page) = True
                    Exit For
                End If
            Next
        End If
        If (r And &HFF&) = 0 Then PQCheckCancel
    Next
    last = 8 + n + groups + (groups - 1) * 2
    PQCheckOutputSize last, cols
    PQCheckOutputSize n + 8, 4
    ReDim textData(1 To n + 8, 1 To 4)
    ReDim layoutData(1 To last, 1 To cols)
    ReDim widths(1 To cols)
    ReDim parts(1 To dataCols)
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
        pageLine = pageLine + 1: partCount = 0
        For c = 1 To dataCols
            s = SafeStr(raw(r, c + 1))
            If Len(s) > 0 Then layoutData(outRow, c) = s
            If PqHasText(s) Then
                partCount = partCount + 1: parts(partCount) = s
                w = CDbl(Len(s)) * 1.5 + 2#
                If w > 60# Then w = 60#
                If w > widths(c) Then widths(c) = w
            End If
        Next
        rowText = JoinStringSlice(parts, partCount, COLUMN_JOIN_DELIMITER)
        ' Abort and preserve existing results if sheet text limits are exceeded; do not silently truncate.
        If Len(rowText) > EXCEL_MAX_CELL_CHARS Then
            RaiseReaderError "CELL_TEXT_TOO_LONG", "Text to be written exceeds the worksheet cell limit. Text will not be truncated."
        End If
        textData(r + 8, 1) = rowText: textData(r + 8, 2) = page: textData(r + 8, 3) = pageLine
        If CBool(hasText(page)) Then
            If partCount > 0 Then textData(r + 8, 4) = "Extracted" Else textData(r + 8, 4) = "Blank"
        Else
            textData(r + 8, 4) = "No text"
            If pageLine = 1 Then
                For c = 1 To cols: layoutData(outRow, c) = Empty: Next
                layoutData(outRow, 1) = "No extractable text is available (for example, an image-only page)."
                mergedRows.Add outRow, cols
            End If
        End If
        priorPage = page: outRow = outRow + 1
        If (r And &HFF&) = 0 Then PQCheckCancel
    Next
    bodyRanges.Add Array(groupStart, outRow - 1, dataCols)
    PQSetPlanHeaders textData, result, n, False
    PQSetPlanHeaders layoutData, result, groups, True
    PQProtectOutputValues textData
    PQProtectOutputValues layoutData
    Set plan = CreateObject("Scripting.Dictionary")
    plan("TextData") = textData: plan("LayoutData") = layoutData
    plan("TextLast") = n + 8: plan("LayoutLast") = last: plan("LayoutCols") = cols
    plan("Widths") = widths: plan("PageGroups") = groups
    Set plan("MergedRows") = mergedRows: Set plan("PageHeaders") = pageHeaders
    Set plan("BodyRanges") = bodyRanges
    Set PQBuildOutputPlan = plan
End Function

Private Sub PQCheckOutputSize(ByVal last As Long, ByVal cols As Long)
    If last < 9 Or last > PQ_OUTPUT_MAX_ROWS Or cols < 1 Or cols > PQ_OUTPUT_MAX_COLS Then RaiseReaderError "OUTPUT_LIMIT", "Worksheet output exceeds the limit of 100,000 rows or 120 columns."
    If CDbl(last) * CDbl(cols) > PQ_OUTPUT_MAX_CELLS Then RaiseReaderError "OUTPUT_LIMIT", "Worksheet output exceeds the limit of 2,000,000 cells."
End Sub

Private Function PQGetOutputTag(ByVal ws As Worksheet) As String
    Dim prop As Object, count As Long
    For Each prop In ws.CustomProperties
        If StrComp(prop.Name, PQ_OUTPUT_PROPERTY, vbTextCompare) = 0 Then
            count = count + 1: PQGetOutputTag = CStr(prop.Value)
        End If
    Next
    If count > 1 Then RaiseReaderError "OUTPUT_METADATA_ERROR", "Duplicate sheet ownership metadata: " & ws.Name
End Function

Private Sub PQSetOutputTag(ByVal ws As Worksheet, ByVal value As String)
    Dim prop As Object, found As Boolean
    For Each prop In ws.CustomProperties
        If StrComp(prop.Name, PQ_OUTPUT_PROPERTY, vbTextCompare) = 0 Then
            If found Then RaiseReaderError "OUTPUT_METADATA_ERROR", "Duplicate sheet ownership metadata."
            prop.Value = value: found = True
        End If
    Next
    If Not found Then ws.CustomProperties.Add Name:=PQ_OUTPUT_PROPERTY, Value:=value
    If StrComp(PQGetOutputTag(ws), value, vbBinaryCompare) <> 0 Then RaiseReaderError "OUTPUT_METADATA_ERROR", "Could not verify sheet ownership metadata."
End Sub

Private Sub PQReadOutputExtent(ByVal ws As Worksheet, ByVal role As String, ByRef last As Long, ByRef cols As Long)
    Dim value As String, pieces As Variant
    value = PQGetOutputTag(ws)
    pieces = Split(value, "|")
    If UBound(pieces) <> 3 Then RaiseReaderError "SHEET_CONFLICT", "A sheet with the same name already exists. Its ownership by this PQ reader cannot be verified, so it will not be modified: " & ws.Name
    If pieces(0) <> PQ_OUTPUT_TAG Or pieces(1) <> role Then RaiseReaderError "SHEET_CONFLICT", "A sheet with the same name is used for another purpose. The update was stopped without modifying it: " & ws.Name
    last = PQOutputUInt(CStr(pieces(2))): cols = PQOutputUInt(CStr(pieces(3)))
    If last = 8 Then
        If role = "TEXT" And cols <> 4 Then RaiseReaderError "OUTPUT_METADATA_ERROR", "Could not verify the text sheet column count."
        If role = "LAYOUT" And cols < 8 Then RaiseReaderError "OUTPUT_METADATA_ERROR", "Could not verify the layout sheet column count."
    Else
        PQCheckOutputSize last, cols
    End If
    If role = "TEXT" And cols <> 4 Then RaiseReaderError "OUTPUT_METADATA_ERROR", "Could not verify the text sheet ownership metadata."
    If role = "LAYOUT" And cols < 8 Then RaiseReaderError "OUTPUT_METADATA_ERROR", "Could not verify the layout sheet ownership metadata."
    If cols > PQ_OUTPUT_MAX_COLS Then RaiseReaderError "OUTPUT_METADATA_ERROR", "Could not verify the column count metadata."
End Sub

Private Function PQOutputUInt(ByVal value As String) As Long
    Dim i As Long, ch As Long
    If Len(value) = 0 Or Len(value) > 6 Then RaiseReaderError "OUTPUT_METADATA_ERROR", "The sheet management number is invalid."
    For i = 1 To Len(value)
        ch = AscW(Mid$(value, i, 1))
        If ch < 48 Or ch > 57 Then RaiseReaderError "OUTPUT_METADATA_ERROR", "The sheet management number is invalid."
    Next
    PQOutputUInt = CLng(value)
End Function

Private Function PQOutputErrorCode(ByVal number As Long, ByVal source As String) As String
    If number = 18 Then
        PQOutputErrorCode = "CANCELLED"
    ElseIf Left$(source, Len(MODULE_NAME) + 1) = MODULE_NAME & "." Then
        PQOutputErrorCode = Mid$(source, Len(MODULE_NAME) + 2)
    Else
        PQOutputErrorCode = "SHEET_UPDATE_ERROR"
    End If
End Function

Private Sub PQSnapshotArea(ByVal area As Range, ByVal dest As Worksheet, ByVal splitAtMerges As Boolean, ByVal plainCopy As Boolean)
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
                PQSnapshotArea area.Resize(half, nc), dest, True, plainCopy
                PQSnapshotArea area.Rows(half + 1).Resize(nr - half, nc), dest, True, plainCopy
                Exit Sub
            Else
                half = nc \ 2
                PQSnapshotArea area.Resize(1, half), dest, True, plainCopy
                PQSnapshotArea area.Columns(half + 1).Resize(1, nc - half), dest, True, plainCopy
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
    PQSnapshotValueFormats area, saved
End Sub

Private Sub PQReadBlockValues(ByVal area As Range, ByRef data As Variant)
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

Private Sub PQSnapshotValueFormats(ByVal source As Range, ByVal target As Range)
    Dim data As Variant, number As Long, description As String, origin As String
    ' Preserve the accepted value-only policy for legacy formulas; never copy shapes.
    PQReadBlockValues source, data
    PQProtectOutputValues data
    target.NumberFormat = "@"
    target.Value2 = data
    PQMirrorSnapshotMerges source, target.Worksheet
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

Private Sub PQMirrorSnapshotMerges(ByVal area As Range, ByVal dest As Worksheet)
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
        PQMirrorSnapshotMerges area.Resize(half, nc), dest
        PQMirrorSnapshotMerges area.Rows(half + 1).Resize(nr - half, nc), dest
    Else
        half = nc \ 2
        PQMirrorSnapshotMerges area.Resize(1, half), dest
        PQMirrorSnapshotMerges area.Columns(half + 1).Resize(1, nc - half), dest
    End If
End Sub

Private Function PQSameCellValue(ByVal a As Variant, ByVal b As Variant) As Boolean
    If IsEmpty(a) Or IsEmpty(b) Then
        If IsError(a) Or IsError(b) Or IsNull(a) Or IsNull(b) Then Exit Function
        PQSameCellValue = (Len(CStr(a)) = 0 And Len(CStr(b)) = 0)
    ElseIf IsError(a) Or IsError(b) Then
        If IsError(a) And IsError(b) Then PQSameCellValue = (CStr(a) = CStr(b))
    ElseIf IsNull(a) Or IsNull(b) Then
        PQSameCellValue = IsNull(a) And IsNull(b)
    ElseIf VarType(a) = vbString Or VarType(b) = vbString Then
        If VarType(a) = vbString And VarType(b) = vbString Then
            PQSameCellValue = (StrComp(CStr(a), CStr(b), vbBinaryCompare) = 0)
        End If
    Else
        PQSameCellValue = (a = b)
    End If
End Function

Private Function PQMatchesPlannedCell(ByRef wanted As Variant, ByRef actual As Variant) As Boolean
    Dim wLen As Long
    If IsEmpty(wanted) And IsEmpty(actual) Then
        PQMatchesPlannedCell = True
        Exit Function
    End If
    If VarType(wanted) = vbString Then
        wLen = Len(wanted)
        If wLen >= 2 Then
            If AscW(wanted) = 39 Then
                If VarType(actual) <> vbString Then Exit Function
                If Len(actual) <> wLen - 1 Then Exit Function
                PQMatchesPlannedCell = (InStr(2, CStr(wanted), CStr(actual), vbBinaryCompare) = 2)
                Exit Function
            End If
        End If
    End If
    PQMatchesPlannedCell = PQSameCellValue(wanted, actual)
End Function

Private Sub PQVerifyPlannedOutput(ByVal ws As Worksheet, ByVal plan As Object, ByVal isLayout As Boolean)
    Dim expected As Variant, actual As Variant, key As Variant
    Dim area As Range, chunk As Range, merged As Range, mergedRows As Object
    Dim first As Long, count As Long, rowsN As Long, cols As Long, r As Long, c As Long
    Dim width As Long, runStart As Long, mergedWidth() As Long

    If isLayout Then
        expected = plan("LayoutData")
        Set mergedRows = plan("MergedRows")
    Else
        expected = plan("TextData")
    End If
    rowsN = UBound(expected, 1): cols = UBound(expected, 2)
    If isLayout Then
        ReDim mergedWidth(1 To rowsN)
        For Each key In Array(4, 5, 6, 8)
            mergedWidth(CLng(key)) = 8
        Next
        For Each key In mergedRows.Keys
            mergedWidth(CLng(key)) = CLng(mergedRows(key))
        Next
    End If
    Set area = ws.Cells(1, 1).Resize(rowsN, cols)
    PQAssertNoOutputFormula area
    ' Keep the worksheet readback bounded even on 32-bit Excel.
    For first = 1 To rowsN Step 4096
        count = rowsN - first + 1
        If count > 4096 Then count = 4096
        Set chunk = area.Cells(first, 1).Resize(count, cols)
        PQReadBlockValues chunk, actual
        For r = 1 To count
            For c = 1 To cols
                If Not PQMatchesPlannedCell(expected(first + r - 1, c), actual(r, c)) Then
                    RaiseReaderError "OUTPUT_VERIFY_FAILED", "Could not verify the text or numbers in the worksheet: " & ws.Name & "!" & chunk.Cells(r, c).Address(False, False)
                End If
            Next c
        Next r
        PQCheckCancel
    Next first

    If Not isLayout Then
        PQVerifyUnmerged area
        Exit Sub
    End If
    For r = 1 To rowsN + 1
        width = 0
        If r <= rowsN Then width = mergedWidth(r)
        If r > rowsN Or width > 0 Then
            If runStart > 0 Then
                PQVerifyUnmerged area.Cells(runStart, 1).Resize(r - runStart, cols)
                runStart = 0
            End If
            If width > 0 Then
                Set merged = area.Cells(r, 1).MergeArea
                If merged.Row <> r Or merged.Column <> 1 Or _
                   merged.Rows.Count <> 1 Or merged.Columns.Count <> width Then
                    RaiseReaderError "OUTPUT_VERIFY_FAILED", "Could not verify the range of a page heading."
                End If
                If width < cols Then PQVerifyUnmerged area.Cells(r, width + 1).Resize(1, cols - width)
            End If
        ElseIf runStart = 0 Then
            runStart = r
        End If
    Next r
End Sub

Private Sub PQVerifyUnmerged(ByVal area As Range)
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

Private Sub PQVerifyCopiedArea(ByVal source As Range, ByVal target As Range, Optional ByVal valuesOnly As Boolean = False)
    Dim a As Variant, b As Variant, va As Variant, vb As Variant
    Dim first As Long, count As Long, rowsN As Long, cols As Long, r As Long, c As Long
    Dim sourceCell As Range, targetCell As Range, sourceChunk As Range, targetChunk As Range
    Dim checkFormulas As Boolean, skipMerge As Boolean, rowHasMerge As Boolean

    rowsN = source.Rows.Count: cols = source.Columns.Count
    If rowsN <> target.Rows.Count Or cols <> target.Columns.Count Then
        RaiseReaderError "OUTPUT_VERIFY_FAILED", "Could not verify the backed-up or restored cell values."
    End If
    If valuesOnly Then
        PQAssertNoOutputFormula target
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
        PQReadBlockValues sourceChunk, a
        PQReadBlockValues targetChunk, b
        For r = 1 To count
            For c = 1 To cols
                If valuesOnly And VarType(a(r, c)) = vbString Then
                    If Len(a(r, c)) > EXCEL_MAX_CELL_CHARS Then _
                        RaiseReaderError "CELL_TEXT_TOO_LONG", "Text to be written exceeds the worksheet cell limit. Text will not be truncated."
                End If
                If Not PQSameCellValue(a(r, c), b(r, c)) Then RaiseReaderError "OUTPUT_VERIFY_FAILED", "Could not verify the backed-up or restored cell values."
                If checkFormulas Then
                    Set sourceCell = sourceChunk.Cells(r, c): Set targetCell = targetChunk.Cells(r, c)
                    va = sourceCell.HasFormula: vb = targetCell.HasFormula
                    If CBool(va) <> CBool(vb) Then RaiseReaderError "OUTPUT_VERIFY_FAILED", "Could not verify the presence or absence of formulas in the backup or restored cells."
                    If CBool(va) Then
                        If Not PQSameCellValue(sourceCell.Formula, targetCell.Formula) Then RaiseReaderError "OUTPUT_VERIFY_FAILED", "Could not verify the backed-up or restored formulas."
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

    PQVerifyNumberFormats source, target
End Sub

Private Sub PQVerifyNumberFormats(ByVal source As Range, ByVal target As Range)
    Dim va As Variant, vb As Variant, r As Long, c As Long, n As Long, half As Long
    va = source.NumberFormat: vb = target.NumberFormat
    If Not IsNull(va) And Not IsNull(vb) Then
        If CStr(va) <> CStr(vb) Then GoTo Mismatch
        Exit Sub
    End If
    If source.Columns.Count > 1 Then
        For c = 1 To source.Columns.Count
            PQVerifyNumberFormats source.Columns(c), target.Columns(c)
        Next c
    Else
        n = source.Rows.Count
        If n > 32 Then
            ' Text sheet columns B and C have a small text header and a long numeric body.
            half = n \ 2
            PQVerifyNumberFormats source.Resize(half, 1), target.Resize(half, 1)
            PQVerifyNumberFormats source.Rows(half + 1).Resize(n - half, 1), target.Rows(half + 1).Resize(n - half, 1)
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
