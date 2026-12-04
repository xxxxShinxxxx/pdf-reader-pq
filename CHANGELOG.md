# Changelog

## 1.00

Initial version of PDF Reader PQ, a single-module Excel VBA library using Power Query's PDF connector. Accepted on 3 December 2026 on the Excel builds listed in the compatibility record.

- Read PDF text, page rows, tables, and table metadata through the three existing public APIs and nine established data keys.
- Generate Japanese and English BAS files from one shared implementation and localization catalog, without additional VBA references.
- Rebuild from the pre-R1 candidate and selectively retain necessary reading, parsing, compatibility, text-safety, and cleanup improvements.
- Use severity-based diagnostics and separate workbook-output recovery from problems that affect the Excel session.
- Keep existing managed Worksheet identity during normal updates. Treat the A1-based output rectangle, including headings, as generated content; protect unrelated values and formulas when expanding.
- Use a separate values-only backup workbook for output rollback. Retain recovery information and backups when restoration cannot be confirmed.
- Replace animated progress with stage messages. Leave both status-bar properties untouched when `showProgress=False`.
- Remove generated execution buttons and their management code. Do not automatically delete old or user-created shapes.
- Remove detailed comment/format inspection and comment-related SaveCopyAs, ZIP, and XML processing.
- Manage owned temporary workbooks and necessary Excel settings; keep formula-like strings as text and reject oversized results without deliberate truncation.
- Provide the fictional invoice example and focused tests tied to current product contracts. Do not carry archived test results forward to changed source.

See [Compatibility](docs/COMPATIBILITY.md), [Migration](docs/MIGRATION.en.md), and [Errors and recovery](docs/ERRORS.en.md).

MIT License · Copyright (c) 2026 Shin
