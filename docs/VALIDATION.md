# Validation — PQ 1.0.3

The pre-split PQ 1.03 behavior was preserved. In each of four combinations (32/64-bit Excel and Japanese/English BAS on Japanese Office), comparison of 8 data cases, 14 worksheet cases and 240 saved positions showed no differences. Output preservation and error recovery were also checked.

Compared with the earlier public PQ 1.00, some worksheet layout blanks are truly empty instead of zero-length strings, and version labels differ. This is not a change caused by the split.

English Office and other deployment environments were not verified for this PQ release. This is scoped verification, not a guarantee for every PDF, workbook, Office installation or performance.

See [SHA256SUMS.txt](../SHA256SUMS.txt) for file identities.
