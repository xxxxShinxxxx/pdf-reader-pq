# Build and source consistency

The distributed VBA module embeds the Common 1.0.2 foundation (src/common/) and the Power Query engine (src/pq/). Python is not required to use the BAS.

Run python scripts/build.py --check from the repository root to compare the generated Japanese CP932/CRLF and English ASCII/CRLF import files and review sources with the tracked bytes. The modPdfReaderPQ.bas file in each import directory is a byte-identical compatibility alias for earlier links.

The public snapshot contains synthetic fixtures and examples. Environment-specific acceptance and GUI automation runners are not included; prior versions remain available in Git history. See [Validation](VALIDATION.md) for verification scope.

Run python scripts/package.py --check to verify the source snapshot hashes.
