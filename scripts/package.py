#!/usr/bin/env python3
"""Create a reproducible source/package snapshot from an explicit public allowlist.

Internal records in the development worktree are never selected implicitly.
Run --check to verify hashes, or --output NEW_DIRECTORY to export a fresh repo
and ZIP. This does not initialize Git, select a license, or publish anything.
"""
from __future__ import annotations
import argparse
import hashlib
import json
from pathlib import Path
import stat
import subprocess
import sys
import zipfile

ROOT = Path(__file__).resolve().parents[1]
PUBLIC_FILES = (
    '.gitattributes',
    '.github/ISSUE_TEMPLATE/bug_report.md',
    '.gitignore',
    'CHANGELOG.md',
    'README.ja.md',
    'README.md',
    'THIRD_PARTY_NOTICES.md',
    'docs/API.ja.md',
    'docs/API.md',
    'docs/COMMON_CONTRACT.ja.md',
    'docs/COMPATIBILITY.md',
    'docs/DEVELOPMENT.md',
    'docs/ERRORS.en.md',
    'docs/ERRORS.ja.md',
    'docs/MIGRATION.en.md',
    'docs/MIGRATION.ja.md',
    'docs/VALIDATION.md',
    'docs/images/layout-output.en.png',
    'docs/images/layout-output.png',
    'docs/images/table-output.en.png',
    'docs/images/text-output.en.png',
    'docs/images/text-output.png',
    'examples/README.md',
    'examples/ReadInvoice.bas',
    'examples/fixtures/invoice_duplicate_total.pdf',
    'examples/fixtures/invoice_missing_total.pdf',
    'examples/fixtures/invoice_valid.pdf',
    'examples/make_invoice_fixtures.py',
    'import_ascii/modPdfReaderPQ.bas',
    'import_ascii/modPdfReaderPQ_en.bas',
    'import_cp932/modPdfReaderPQ.bas',
    'import_cp932/modPdfReaderPQ_ja.bas',
    'scripts/build.py',
    'scripts/localize.py',
    'scripts/package.py',
    'source/en/modPdfReaderPQ.bas',
    'source/modPdfReaderPQ.bas',
    'src/common/api.basfrag',
    'src/common/clock.basfrag',
    'src/common/en.json',
    'src/common/errors.basfrag',
    'src/common/execution.basfrag',
    'src/common/options.basfrag',
    'src/common/output_backup.basfrag',
    'src/common/output_boundary.basfrag',
    'src/common/output_declarations.basfrag',
    'src/common/output_dimensions.basfrag',
    'src/common/output_restore.basfrag',
    'src/common/output_snapshot.basfrag',
    'src/common/output_tags.basfrag',
    'src/common/output_target.basfrag',
    'src/common/output_verification.basfrag',
    'src/common/output_view.basfrag',
    'src/common/path.basfrag',
    'src/common/session_setup.basfrag',
    'src/common/state.basfrag',
    'src/common/utilities.basfrag',
    'src/pq/data.basfrag',
    'src/pq/en.json',
    'src/pq/module.basfrag',
    'src/pq/output.basfrag',
    'src/pq/query.basfrag',
    'src/pq/query_template.m',
    'src/pq/run.basfrag',
    'src/pq/session.basfrag',
    'src/pq/utilities.basfrag',
    'tests/fixtures/blank.pdf',
    'tests/fixtures/corrupt.pdf',
    'tests/fixtures/encrypted.pdf',
    'tests/fixtures/normal.pdf',
    'tests/fixtures/wrong.txt',
    'tests/fixtures/日本語#(literal).pdf',
    'tests/make_fixtures.py',
    'tests/reader_contract.ps1',
    'tests/vba_invoice_tests.bas',
)


def reject_link_paths(path):
    """Reject links at every existing path component, including Windows junctions."""
    for component in (path, *path.parents):
        try:
            info = component.lstat()
        except FileNotFoundError:
            continue
        reparse = getattr(info, "st_file_attributes", 0) & getattr(stat, "FILE_ATTRIBUTE_REPARSE_POINT", 0)
        if stat.S_ISLNK(info.st_mode) or reparse:
            raise ValueError("Symlink or reparse-point path is not allowed: " + str(component))


def collect():
    names = list(PUBLIC_FILES)
    if (ROOT / "LICENSE").is_file():
        names.append("LICENSE")
    output = {}
    for name in sorted(names):
        path = ROOT / name
        reject_link_paths(path)
        if not path.is_file():
            raise ValueError("Missing public asset: " + name)
        try:
            path.resolve(strict=True).relative_to(ROOT.resolve(strict=True))
        except ValueError:
            raise ValueError("Public asset resolves outside the repository: " + name)
        output[name] = path.read_bytes()
    sums = "".join(hashlib.sha256(data).hexdigest() + "  " + name + "\n" for name, data in output.items())
    output["SHA256SUMS.txt"] = sums.encode("utf-8")
    return output


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--check", action="store_true")
    parser.add_argument("--output", type=Path)
    parser.add_argument("--require-license", action="store_true", help="refuse packaging without an approved LICENSE file")
    args = parser.parse_args()
    if args.check and args.output:
        parser.error("Choose --check or --output")
    try:
        destination = None
        if args.output:
            destination = args.output.absolute()
            reject_link_paths(destination)
            if destination.exists():
                raise ValueError("Use a new output directory; existing files are never overwritten")
            destination = destination.resolve()
        files = collect()
        checksums = ROOT / "SHA256SUMS.txt"
        reject_link_paths(checksums)
        if checksums.exists() and not checksums.is_file():
            raise ValueError("SHA256SUMS.txt must be an ordinary file or absent")
        if args.require_license and "LICENSE" not in files:
            raise ValueError("An owner-approved LICENSE file is required before publication")
        subprocess.run([sys.executable, str(ROOT / "scripts/build.py"), "--check"], check=True, stdout=subprocess.DEVNULL)
        if args.check:
            if not checksums.is_file() or checksums.read_bytes() != files["SHA256SUMS.txt"]:
                raise ValueError("SHA256SUMS.txt differs from the public source snapshot")
        else:
            checksums.write_bytes(files["SHA256SUMS.txt"])
        report = {"status": "PASS", "scope": "package integrity only; not release approval", "public_files": len(files), "license_present": "LICENSE" in files}
        if destination is not None:
            destination.mkdir(parents=True)
            repo = destination / "repo"
            for name, data in files.items():
                path = repo / name
                path.parent.mkdir(parents=True, exist_ok=True)
                path.write_bytes(data)
                if path.read_bytes() != data:
                    raise ValueError("Export readback differs: " + name)
            archive = destination / "PDF_Reader_PQ_1.0.3_source.zip"
            with zipfile.ZipFile(archive, "w", zipfile.ZIP_DEFLATED, compresslevel=9) as z:
                for name, data in sorted(files.items()):
                    info = zipfile.ZipInfo("PDF_Text_Reader_PQ_1.0.3/" + name, (2000, 1, 1, 0, 0, 0))
                    info.create_system = 3
                    info.external_attr = 0o100644 << 16
                    info.compress_type = zipfile.ZIP_DEFLATED
                    z.writestr(info, data, compresslevel=9)
            with zipfile.ZipFile(archive) as z:
                if z.testzip() is not None or any(z.read("PDF_Text_Reader_PQ_1.0.3/" + name) != data for name, data in files.items()):
                    raise ValueError("Archive readback differs")
            report.update(archive=archive.name, bytes=archive.stat().st_size, sha256=hashlib.sha256(archive.read_bytes()).hexdigest())
            (destination / "PACKAGE_MANIFEST.json").write_text(json.dumps(report, indent=2) + "\n", encoding="utf-8")
        print(json.dumps(report, indent=2))
        return 0
    except (OSError, ValueError, subprocess.CalledProcessError) as exc:
        print("Packaging failed: " + str(exc), file=sys.stderr)
        return 1

if __name__ == "__main__":
    raise SystemExit(main())
