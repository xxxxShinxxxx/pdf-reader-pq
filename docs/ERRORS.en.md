# PDF Reader PQ 1.0.3 errors and recovery

[日本語](ERRORS.ja.md) · [API](API.md) · [Migration](MIGRATION.en.md)

Ordinary failures return control to the caller. Check the Boolean from `PDF_ReadText`, or the Dictionary's `Success` from `PDF_ReadTextFromPath`. `Nothing` is possible when the result Dictionary itself cannot be allocated. The APIs do not show error MsgBoxes or use `End`, `Stop`, or `Application.Quit`.

## Severity and result

| Severity | Meaning | Result and next action |
|---|---|---|
| 0 | Normal. Required reading, parsing, output, and critical cleanup completed. | `True` / `Success=True`. |
| 1 | Warning. Optional display or appearance failed, or a supported compatibility fallback succeeded, without affecting result correctness or safety. | `True` / `Success=True`. Inspect `Warnings`. |
| 2 | This call failed. Examples include cancellation, input or environment errors, a conflict detected before output, or a write failure followed by successful rollback. | `False` / `Success=False`. Correct the cause before retrying. |
| 3 | Safe cleanup or recovery could not be confirmed. | `False` / `Success=False`, with `RecoveryRequired=True`. Further calls in the affected scope are restricted. |

On success, `ErrorCode` and `ErrorMessage` are empty. Warnings are stored in `Warnings`, a String with line breaks between messages. Required work is not treated as optional merely to return success.

On failure, `Text` is empty, `PageCount` is 0, `RawRows` is Empty, and `Tables` and `TableInfo` are empty Collections. Do not treat incomplete extraction as a successful result.

`PDF_GetLastError` returns `ErrorCode`, `ErrorMessage`, and the nine diagnostic keys documented in the [API](API.md). Retrieve and record it after the call you need to diagnose. A reentrant call rejected with `BUSY` does not overwrite the diagnostic state of the main call in progress.

## Primary errors and cleanup errors

`ErrorCode`, `ErrorStage`, `NativeErrorNumber`, `NativeErrorSource`, and `NativeErrorDescription` describe the captured primary error. The Native fields contain the original VBA `Err` information; that information can also describe an error raised by the library itself.

If cleanup also fails, the primary error is retained. Details are appended to `ErrorMessage`, and Severity and RecoveryScope can be raised. Do not infer severity from the code alone. For example, a primary `SHEET_UPDATE_ERROR` can remain the code while rollback failure raises Severity to 3.

Unknown errors are not retried unconditionally. An explicit compatibility fallback, such as retrying after confirmed lack of Implementation 1.3 support, is limited to one fallback attempt. If the required work then completes, the result succeeds with a warning.

## RecoveryScope

| Value | Meaning |
|---|---|
| Empty | This call has not added a recovery restriction. |
| `WORKBOOK` | Restricts worksheet output through this module. When the problem is confined to output recovery, `PDF_ReadTextFromPath` remains available for data retrieval. |
| `MODULE_SESSION` | A critical Excel setting could not be restored, an owned temporary workbook could not be closed, or a similar session problem occurred. Restricts both reading APIs in this module. |

If both scopes are affected, `MODULE_SESSION` takes precedence. Restrictions are held in this VBA module's memory. There is no persistent recovery state engine or automatic repair engine.

`RecoveryRequired` describes **this call's result**. If output recovery is still pending but a later data-only call succeeds, that later result has `RecoveryRequired=False`. This does not resolve the output problem. The next worksheet call reports the remaining output restriction.

## OutputState

| Value | State of this call's worksheet update |
|---|---|
| `UNTOUCHED` | Worksheet writing has not started. Also the normal state for a data-only call. |
| `WRITING` | An update is in progress. Normally replaced before return; if returned, do not treat the output as complete. |
| `ROLLED_BACK` | The operation to restore old managed values and metadata completed. This does not mean complete restoration of custom formulas, formatting, or comments. |
| `PUBLISHED` | New output values and metadata were written. Critical cleanup can still fail and make the final result a failure. |
| `ROLLBACK_FAILED` | Recovery could not be confirmed. Preserve and inspect the remaining output and backup workbook. |

**A `False` return does not necessarily mean the sheets are unchanged.** Examine OutputState and Severity together. For example, failure to close a temporary workbook after `PUBLISHED` results in Severity 3 even though the output exists. `UNTOUCHED` also refers to the current call; it does not establish that a previous recovery problem has been resolved.

## Common error codes

Codes are shared between language editions. Explanations are localized by edition; details from Excel or Power Query can use the environment's language. The following table groups codes for diagnosis.

| Category | Codes | Suggested action |
|---|---|---|
| Cancellation and reentry | `CANCELLED`, `BUSY` | Treat cancellation as an ordinary failure. Wait for an active call to finish. |
| Arguments and paths | `EMPTY_PATH`, `INVALID_PATH`, `INVALID_EXTENSION`, `FILE_NOT_FOUND`, `INVALID_OPTION`, `INVALID_CALL`, `DIALOG_ERROR` | Check the path, Boolean options, and calling context. Do not call from worksheet formulas. |
| Reading environment | `PQ_UNSUPPORTED`, `PQ_CREDENTIAL_REQUIRED`, `PQ_PRIVACY_BLOCKED`, `ACCESS_DENIED` | Check PQ support, file access, credentials, and privacy settings. |
| PDF and extraction | `PDF_ENCRYPTED`, `PQ_REFRESH_ERROR`, `NO_TEXT_EXTRACTED`, `NO_PAGE_DATA` | Check whether the PDF is readable and contains the required text. OCR and password removal are not provided. |
| Data and capacity | `INVALID_PQ_SCHEMA`, `INVALID_PQ_DATA`, `INVALID_RESULT`, `PDF_TOO_LARGE`, `CELL_TEXT_TOO_LONG`, `OUTPUT_LIMIT` | Review the PDF and [API limits](API.md#requirements-and-limits). Overlong data is not silently truncated. |
| Workbook and sheets | `INVALID_WORKBOOK`, `WORKBOOK_PROTECTED`, `SHEET_PROTECTED`, `NO_VISIBLE_SHEET`, `SHEET_TYPE_CONFLICT`, `SHEET_CONFLICT` | Check the target, protection, names, and presence of a visible sheet. Use [manual migration](MIGRATION.en.md) for untagged old sheets. |
| Managed range and writing | `OUTPUT_RANGE_CONFLICT`, `OUTPUT_METADATA_ERROR`, `OUTPUT_VERIFY_FAILED`, `SHEET_UPDATE_ERROR` | Inspect values or formulas in expansion cells, ownership metadata, and output state. Do not fabricate tags to bypass a conflict. |
| Recovery and cleanup | `OUTPUT_ROLLBACK_FAILED`, `OUTPUT_RECOVERY_REQUIRED`, `CLEANUP_FAILED`, `RECOVERY_REQUIRED` | Inspect Severity, RecoveryScope, and OutputState, then follow the recovery procedure below. |
| Other | `UNEXPECTED_ERROR` | Record the original Err information and explanation. Investigate before repeatedly retrying. |

## Recovery procedure for Severity 3

When old output exists, the rollback backup is a **separate, initially unsaved workbook containing the managed values**. It is retained when recovery cannot be confirmed. It is not a complete workbook clone and does not back up custom formulas, formatting, or comments. A backup workbook is not present in every failure case.

1. Do not overwrite a previous good file with the affected workbook. Record the error code, explanation, Severity, RecoveryScope, OutputState, and original Err information.
2. **Before closing Excel or reopening the host workbook, use Excel's Save As to save any retained backup workbook to a separate file.** Check the workbook name in the error message and its contents. A values-only backup can be saved as an `.xlsx` file. If preserving the affected host workbook's current state, save that under another name as well.
3. Compare the saved backup values with the current output. Rescue required values to an ordinary separate sheet, or restore them after inspection. Custom formulas are represented only by their calculated values at backup time. Use a full original workbook backup when formulas or formatting are also needed.
4. If the output sheets and their ownership metadata cannot be confirmed safe, preserve them, rename them, and generate fresh output using the [migration procedure](MIGRATION.en.md). Review dependent formulas and macros too.
5. For `MODULE_SESSION`, also inspect the failed critical Excel settings and remaining owned temporary workbooks. Restore the intended pre-call settings and preserve necessary information before handling a workbook confirmed to belong to this operation. Do not indiscriminately reset every setting to defaults or terminate other workbooks or Excel processes.
6. After checking the values, settings, and temporary resources, reopen the workbook containing the library to clear its in-memory restriction, then retry. Resetting VBA or reopening a workbook alone is not evidence that recovery succeeded. If Excel itself must be restarted, preserve other open workbooks first.

Save the recovery backup first even when the data-only API remains available.

## Cancellation and optional display failures

Cancelling the PDF picker or pressing Esc is reported as `CANCELLED`. Esc is accepted at safe boundaries. Immediate interruption during synchronous Power Query execution is not guaranteed. Writing, rollback, and critical cleanup are not abandoned halfway through in response to cancellation.

Status-bar, optional appearance, and optional visibility failures are warnings when result safety is unaffected. Cancellation handling remains active with `showProgress=False`. Failure to restore critical Excel settings or close an owned temporary workbook is distinct from an optional display warning and results in Severity 3.

MIT License · Copyright (c) 2026 Shin
