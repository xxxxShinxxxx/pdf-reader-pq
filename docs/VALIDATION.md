# Validation

## Published import files and final validation

The final distribution adds 24 full-line API comments per language to the original accepted implementation. Its executable lines, declarations, string literals and existing comments are identical to the runtime-tested baseline; removal of only the new comment lines reproduces every original source line. The build and package consistency checks were repeated. On Japanese Windows with 64-bit Excel 2024 (16.0.20625.20174), both exact final import files passed all 104 acceptance checks, including observed VBE compilation, actual PDF extraction, sheet updates, error handling, settings and resource cleanup. Excel Quit returned with zero workbooks; an Excel process can remain temporarily. The 32-bit native results below apply to the original comment-free baseline.

| Final import file | SHA-256 |
|---|---|
| `import_cp932/modPdfReaderPQ.bas` | `995c4018b35010f720492c243b18bc5746d32d2c0161e34837ede273715d9fb3` |
| `import_ascii/modPdfReaderPQ.bas` | `a1d7f1754d226a726df96834c0bda308765a4ba843dc6c719e8c15c85fe85fc2` |

The earlier native results and hashes below refer to the original 1,990-line baseline. The final 2,014-line import files were independently retested on 64-bit Excel as described above.

This record describes the PDF Reader PQ 1.00 rebuild and the exact import files below. Unmodified-module acceptance, diagnostic fault injection, example tests, and interactive checks have separate outcomes. A successful category does not imply that the remaining categories or publication approval are complete.

See [Compatibility](COMPATIBILITY.md) for runtime requirements and [Building and testing](DEVELOPMENT.md) for the current development workflow.

## Tested product identity

The rebuilt product contains 1,990 physical lines and 77 procedures. The product source has not changed to address the diagnostic-harness problem described below.

| Distribution file | Encoding | SHA-256 |
|---|---|---|
| `import_cp932/modPdfReaderPQ.bas` | Japanese CP932, CRLF | `a993f8da853045ad1838e7c18b2b835fc19d8f6ff3253c1e0f8e496a8956a344` |
| `import_ascii/modPdfReaderPQ.bas` | English ASCII, CRLF | `33538ac6964e491dd561bbff1e1ce73c74f845090951854226aaed9f05987967` |

The development machine ran Japanese Excel 2024 on Japanese Windows. Acceptance of the import files above covered 32-bit build 16.0.20625.20142 and 64-bit build 16.0.20625.20174 on 3 December 2026. The 32-bit tests were run on 2 December.

## Unmodified product results

| Check | Result for the current rebuild |
|---|---|
| Japanese distribution BAS | **PASS — 104 acceptance checks**. Imported unchanged and compiled through the observed VBE Compile command. |
| English distribution BAS | **PASS — 104 acceptance checks**. Imported unchanged and compiled through the observed VBE Compile command. |
| Public API and output behavior | Both runs passed the eight public-input cases, returned-data checks, sheet output, protection and same-name conflicts, longer/shorter updates, all four visibility combinations, preservation of user shapes and data outside managed ranges, and required settings/resource cleanup. |
| Public-fixture language comparison | **PASS** for all eight cases: language-independent types, values, array lower bounds, Tables, and TableInfo matched. Localized messages are not required to be identical; each run validates its own returned PDF path. |
| Consecutive worksheet reads of the two regression PDFs | The Japanese edition completed four reads on 32-bit Excel. On 64-bit Excel each edition completed the short, long, short, long sequence and then read both PDFs through the data API. |
| Owner's two private PDFs: data APIs | **PASS on the development environment** for both PDFs in Japanese and English. The Japanese data reads followed the consecutive worksheet run. |
| Private-PDF baseline comparison | The established data contracts matched across the selected pre-R1 Japanese baseline candidate, rebuilt Japanese BAS, and rebuilt English BAS for both PDFs. |

The two-PDF result establishes a successful regression run on the development machine. **The exact BAS previously used successfully by the owner has not been identified conclusively.** The selected pre-R1 candidate is a comparison baseline, not proof of that historical file's identity. The reported failure environment, Excel build 17932.20360, also remains untested with this rebuild.

The 104-check acceptance reports exercise the unmodified import artifacts. They do not contain the injected failures used by the separate diagnostic harness. The preserved original Worksheet identity, generated-button absence, and ordinary cleanup checks belong to this current acceptance flow, not to the removed button-management or full-format preservation specifications.

## Focused diagnostic results and retained failure history

Focused diagnostics use a disposable instrumented copy and record its hash alongside the original product hash. They verify representative failure paths; the diagnostic copy is not a distribution BAS.

| Diagnostic scope | Current status |
|---|---|
| Eleven execution/output cases | **PASS**: optional status failure; no status access with `showProgress=False`; write rollback; output-only recovery restriction and backup retention; global restriction after temporary-workbook closure failure; independent critical-setting restoration; safe-boundary cancellation; old/new range differences; formula-like strings; Implementation 1.3 fallback; unsupported PQ. |
| Four parser cases | **PASS on the corrected-harness rerun**: page identifiers, table trailing empty columns, non-2D input rejection, and reduced size limits. |
| Compilation, case count, and resources | **PASS** for all three checks, including actual VBE compilation. |
| Final focused suite result | **PASS — 18/18**: 15 representative cases and three supporting checks. No runner errors or cleanup errors; the owned Excel process exited naturally. |

The successful diagnostic CP932 import has SHA-256 `7ccf648df090fab866883f6e4929339b6e2ebb732f004dc754fe3bffd1ed488e`. It is a disposable test artifact, not either distribution file listed above.

Earlier diagnostic runs remain failed evidence. The first parser attempt reported a secondary type-mismatch error and did not complete the remaining parser checks. Subsequent diagnostics isolated a harness defect: `ClearLastError:` was interpreted as a VBA label, leaving the preceding `PQ_UNSUPPORTED` state in the parser cases. An explicit reset call fixed the helper, and the corrected copy passed all 15 cases and three supporting checks. The product already used a separate-line call and remained unchanged throughout this correction.

The first invoice-example run passed 13 of 14 cases; the remaining assertion compared a returned Windows path with case-sensitive equality. The corrected test records both paths and compares case-insensitively. Both language runs then passed all 14 cases; no product or invoice-parser code change was made. The failed run is retained.

The cancellation case injects native error 18 at an existing safe boundary. It does not establish physical Esc-key behavior or immediate interruption during synchronous Power Query execution. Likewise, injected compatibility failures exercise the fallback path; they do not constitute a real run on an older connector installation.

## Remaining checks and environment limits

| Area | Current status |
|---|---|
| Invoice example, Japanese and English | **PASS — 14 cases per edition**, plus observed VBE compilation and normal cleanup. The sample and product BAS were unchanged by a test-only path-comparison correction. |
| File-picker cancellation | A normal dialog close was observed on 32-bit Excel. On 64-bit Excel an OS Esc keystroke to each edition returned CANCELLED with severity 2. Both restored settings and resources. |
| Esc during a read | On the 64-bit retry, each edition received Windows Esc in its foreground Excel window, returned CANCELLED with severity 2 and an empty payload, and then read a normal PDF successfully. An earlier Japanese run completed the read after one Esc. Immediate cancellation during synchronous refresh depends on timing. |
| Replacement release images | **PASS**: five current output PDFs exported by Excel, each confirmed as one page, rendered with Poppler, and visually reviewed. They use the synthetic public fixture and are labeled as exported output. A prior foreground-dependent screenshot attempt failed without saving an image and is retained as failed evidence. |
| Current rebuild on 64-bit Excel | Both editions passed 104 checks. All eight public payloads and both private data payloads matched across the editions and their 32-bit references. The 15 representative diagnostic cases and three supporting checks passed on the diagnostic copy. |
| Reported failure environment, build 17932.20360 | Not tested. Development-machine success does not close this confirmation. |
| Exact formerly working owner BAS | Unresolved. Preserve the candidate provenance and do not label a guessed file as the confirmed historical version. |
| English Windows/Excel and real UNC share | Not verified. |
| Product acceptance | Version 1.00 accepted on 3 December 2026 for the tested builds. Final publication was authorized by the owner. |
| Excel process after Quit | The owner accepts an Excel process remaining after Quit. The six public, sample and sequence runs on 64-bit Excel exited within five seconds. The interactive and diagnostic runs returned from Quit with zero workbooks and could remain beyond five seconds. Functional results are assessed from the API, workbook resources and settings. |

Source-level 32/64-bit portability, stage-only status handling, and removal of the threaded-comment APIs do not substitute for the outstanding environment tests. Synthetic fixtures and two private PDFs do not establish support for every document. Reduced diagnostic limits check rejection logic; they are not a large-PDF memory or performance guarantee.

## Reproduction and evidence handling

Use the current rebuild's `run_rebuild_acceptance.ps1`, focused instrumenter/runner, example runner, and interactive runner as described in [Building and testing](DEVELOPMENT.md). These are development tools run under the project's SEVORIS session, lock, work-unit, and GUI rules. They are not required for normal user installation. Do not substitute archived full/release/button tests or older source results.

Build checks confirm assembly, encodings, localization, and generated bytes; they do not compile or execute VBA. Native reports record the import hash, Excel build/bitness, individual outcomes, and cleanup. Fault-injection reports additionally identify the disposable diagnostic source and its manifest. Keep unsuccessful attempts and the reason for any rerun with that evidence; never convert an unavailable, failed, or skipped check into a pass.

Raw reports, private PDFs, machine-specific configurations, and generated diagnostic workbooks/BAS files remain private and outside the public package. Public summaries contain only reviewed results and identifying hashes. After a product or localization change, rebuild and repeat the affected checks against the new bytes. Package checksums describe package contents, not acceptance or publication approval.

MIT License · Copyright (c) 2026 Shin
