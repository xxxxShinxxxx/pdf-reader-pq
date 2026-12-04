# Validation

PDF Reader PQ 1.00 was verified in desktop Excel 2024 on Japanese Windows with Japanese Excel.

| Environment | Verified module |
|---|---|
| 32-bit, 16.0.20625.20142 | Japanese and English editions before API documentation comments were added |
| 64-bit, 16.0.20625.20174 | Japanese and English final distribution files |

The added comments do not change executable code, declarations, or string literals. The final distribution was imported, compiled in VBE, and exercised on 64-bit Excel.

## Verification scope

- Public API return values, text/table extraction, Japanese and English data equivalence
- Worksheet creation and updates, output conflicts, and ordinary error handling
- Excel settings and owned workbook cleanup
- Invoice example and representative failure/cancellation paths

These checks cover the tested environments and fixtures, not every PDF or Excel installation. Immediate cancellation during synchronous Power Query refresh is not guaranteed. Other Excel builds, English Windows/Excel, and real UNC shares remain unverified.

## Final import file hashes

| File | SHA-256 |
|---|---|
| `import_cp932/modPdfReaderPQ.bas` | `995c4018b35010f720492c243b18bc5746d32d2c0161e34837ede273715d9fb3` |
| `import_ascii/modPdfReaderPQ.bas` | `a1d7f1754d226a726df96834c0bda308765a4ba843dc6c719e8c15c85fe85fc2` |

For reproducibility, the earlier 32-bit tested import hashes were:

- Japanese: `a993f8da853045ad1838e7c18b2b835fc19d8f6ff3253c1e0f8e496a8956a344`
- English: `33538ac6964e491dd561bbff1e1ce73c74f845090951854226aaed9f05987967`

[Compatibility and limits](COMPATIBILITY.md) · [Build and test instructions](DEVELOPMENT.md)
