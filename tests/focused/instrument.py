#!/usr/bin/env python3
"""Create a disposable VBA diagnostic copy; never write the input source."""
from __future__ import annotations

import argparse
import hashlib
import json
import re
from datetime import datetime, timezone
from pathlib import Path


HERE = Path(__file__).resolve().parent


def sha256(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--source", type=Path, required=True)
    parser.add_argument("--out", type=Path, default=HERE / "generated")
    parser.add_argument("--expected-sha256")
    args = parser.parse_args()
    source_path = args.source.resolve()
    output_root = args.out.resolve()
    original = source_path.read_bytes()
    original_hash = sha256(original)
    if args.expected_sha256 and original_hash != args.expected_sha256.lower():
        raise SystemExit("Input SHA-256 differs from --expected-sha256")
    text = original.decode("utf-8-sig").replace("\r\n", "\n")
    if "PQ_TestRun" in text or "mPQTestFault" in text:
        raise SystemExit("Input is already instrumented")
    changes: list[dict[str, str]] = []

    def patch(procedure: str, old: str, new: str, purpose: str) -> None:
        nonlocal text
        pattern = rf"^(?:Public|Private) (Function|Sub) {re.escape(procedure)}\b"
        starts = list(re.finditer(pattern, text, re.MULTILINE))
        if len(starts) != 1:
            raise ValueError(f"Expected one procedure: {procedure}")
        start = starts[0]
        end = re.search(rf"^End {start.group(1)}\s*$", text[start.end():], re.MULTILINE)
        if end is None:
            raise ValueError(f"Missing procedure end: {procedure}")
        stop = start.end() + end.end()
        body = text[start.start():stop]
        if body.count(old) != 1:
            raise ValueError(f"Anchor changed or ambiguous in {procedure}: {old!r}")
        text = text[:start.start()] + body.replace(old, new, 1) + text[stop:]
        changes.append({"procedure": procedure, "purpose": purpose})

    patch("PQSetStage", "    Application.StatusBar = message\n",
          "    mPQTestStatusStage = mPQTestStatusStage + 1\n"
          "    If mPQTestFault = \"STATUS\" Then Err.Raise PQ_TEST_ERROR + 1, \"PQ_DIAG.Status\", \"Injected status write failure.\"\n"
          "    Application.StatusBar = message\n", "Stage setter count and optional status failure")
    patch("PQCaptureOptional", "    value = CallByName(Application, name, VbGet)\n",
          "    If name = \"StatusBar\" Or name = \"DisplayStatusBar\" Then mPQTestStatusCapture = mPQTestStatusCapture + 1\n"
          "    value = CallByName(Application, name, VbGet)\n", "Count actual status capture attempts")
    patch("PQSetOptional", "    CallByName Application, name, VbLet, value\n",
          "    If name = \"StatusBar\" Or name = \"DisplayStatusBar\" Then mPQTestStatusSet = mPQTestStatusSet + 1\n"
          "    CallByName Application, name, VbLet, value\n", "Count actual status setting and restoration attempts")
    patch("PQCheckCancel", "    If mSessionActive And Not mCritical And Not mInFinish Then DoEvents\n",
          "    If mSessionActive And Not mCritical And Not mInFinish Then\n"
          "        If mPQTestFault = \"CANCEL\" Then\n"
          "            mPQTestFault = \"\"\n"
          "            Err.Raise 18, \"PQ_DIAG.Cancel\", \"Injected user interrupt.\"\n"
          "        End If\n"
          "        DoEvents\n"
          "    End If\n", "One Err 18 at the existing safe cancellation boundary")
    patch("PQRestoreCritical", "    CallByName Application, name, VbLet, value\n",
          "    If name = \"DisplayAlerts\" Then mPQTestRestoreAlerts = mPQTestRestoreAlerts + 1\n"
          "    If name = \"EnableCancelKey\" Then mPQTestRestoreCancel = mPQTestRestoreCancel + 1\n"
          "    If name = \"EnableEvents\" And mPQTestFault = \"RESTORE_EVENTS\" Then Err.Raise PQ_TEST_ERROR + 5, \"PQ_DIAG.RestoreEvents\", \"Injected event restoration failure.\"\n"
          "    CallByName Application, name, VbLet, value\n", "Fail one critical restore and count independent restores")
    patch("PQCloseOwnedWorkbook", "    name = wb.Name\n",
          "    name = wb.Name\n"
          "    If wb Is mReadBook Then\n"
          "        mPQTestReadClose = mPQTestReadClose + 1\n"
          "        If mPQTestFault = \"TEMP_CLOSE\" Then Err.Raise PQ_TEST_ERROR + 4, \"PQ_DIAG.CloseTemp\", \"Injected read workbook close failure.\"\n"
          "    End If\n", "Fail the actual reading workbook close inside its handler")
    patch("ReadPdfCore", "    If Not ExecutePdfPowerQuery(cleanPath, includeTables, maxRows, maxCols, maxCells, rawData) Then Exit Sub\n",
          "    If mPQTestUseFake Then\n"
          "        Set result = mPQTestFakeResult\n"
          "        Exit Sub\n"
          "    End If\n"
          "    If Not ExecutePdfPowerQuery(cleanPath, includeTables, maxRows, maxCols, maxCells, rawData) Then Exit Sub\n", "Small result fixture for execution and output tests only")
    patch("ExecutePdfPowerQuery", "        refreshOK = lo.QueryTable.Refresh(BackgroundQuery:=False)\n",
          "        mPQTestRefreshAttempts = mPQTestRefreshAttempts + 1\n"
          "        If mPQTestFault = \"IMPL13_ONCE\" And mPQTestRefreshAttempts = 1 Then\n"
          "            Err.Raise 1004, \"PQ_DIAG.Refresh\", \"The 'Implementation' option is not supported.\"\n"
          "        ElseIf mPQTestFault = \"PQ_UNSUPPORTED\" Then\n"
          "            Err.Raise 1004, \"PQ_DIAG.Refresh\", \"Expression.Error: The name 'Pdf.Tables' wasn't recognized.\"\n"
          "        Else\n"
          "            refreshOK = lo.QueryTable.Refresh(BackgroundQuery:=False)\n"
          "        End If\n", "One Implementation fallback or unsupported Pdf.Tables without retry")
    patch("PQBackupOutput", "        Set backup = Application.Workbooks.Add(xlWBATWorksheet)\n",
          "        Set backup = Application.Workbooks.Add(xlWBATWorksheet)\n"
          "        Set mPQTestBackup = backup\n", "Retain only the diagnostic output backup reference")
    patch("PQWriteOutput", "    Set ws = snap(\"Sheet\")\n",
          "    If CStr(snap(\"Role\")) = \"LAYOUT\" And (mPQTestFault = \"WRITE_SECOND\" Or mPQTestFault = \"ROLLBACK\") Then\n"
          "        Err.Raise PQ_TEST_ERROR + 2, \"PQ_DIAG.WriteSecond\", \"Injected failure before the second sheet changes.\"\n"
          "    End If\n"
          "    Set ws = snap(\"Sheet\")\n", "Fail before the second sheet Changed flag or mutation")
    patch("PQRestoreOutput", "    Set ws = snap(\"Sheet\")\n",
          "    If CStr(snap(\"Role\")) = \"TEXT\" And mPQTestFault = \"ROLLBACK\" Then\n"
          "        Err.Raise PQ_TEST_ERROR + 3, \"PQ_DIAG.Rollback\", \"Injected first sheet restoration failure.\"\n"
          "    End If\n"
          "    Set ws = snap(\"Sheet\")\n", "Representative output recovery failure inside its handler")

    declarations = (HERE / "declarations.basfrag").read_text(encoding="ascii")
    helpers = (HERE / "helpers.basfrag").read_text(encoding="ascii")
    first = re.search(r"^(?:Public|Private) (?:Function|Sub)\b", text, re.MULTILINE)
    if first is None:
        raise ValueError("No first procedure")
    text = text[:first.start()] + declarations + "\n" + text[first.start():]
    text = text.rstrip() + "\n\n" + helpers.rstrip() + "\n"
    if text.count("Option Explicit") != 1:
        raise ValueError("Expected exactly one Option Explicit")
    names = re.findall(r"^(?:Public|Private) (?:Function|Sub) (\w+)", text, re.MULTILINE)
    if len(names) != len(set(name.lower() for name in names)):
        raise ValueError("Duplicate procedure name")
    starts = len(names)
    ends = len(re.findall(r"^End (?:Function|Sub)$", text, re.MULTILINE))
    if starts != ends:
        raise ValueError("Procedure boundaries differ")
    outputs = {
        "source": (output_root / "source" / "modPdfReaderPQ.bas", text.encode("utf-8")),
        "import_cp932": (output_root / "import_cp932" / "modPdfReaderPQ.bas", text.replace("\n", "\r\n").encode("cp932")),
    }
    for key, (path, content) in outputs.items():
        if path.resolve() == source_path:
            raise ValueError("Refusing to overwrite product source")
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_bytes(content)
    manifest = {
        "purpose": "Disposable native diagnostic build; never distribute or publish",
        "created_utc": datetime.now(timezone.utc).isoformat(),
        "product_source": {"path": str(source_path), "sha256": original_hash, "bytes": len(original)},
        "instrumenter_sha256": sha256(Path(__file__).read_bytes()),
        "helpers_sha256": sha256((HERE / "helpers.basfrag").read_bytes()),
        "declarations_sha256": sha256((HERE / "declarations.basfrag").read_bytes()),
        "diagnostic_outputs": {key: {"path": str(path), "sha256": sha256(content), "bytes": len(content)}
                               for key, (path, content) in outputs.items()},
        "product_procedures": len(names) - len(re.findall(r"^(?:Public|Private) (?:Function|Sub)\b", helpers, re.MULTILINE)),
        "diagnostic_procedures": len(names),
        "diagnostic_lines": len(text.splitlines()),
        "hooks": changes,
        "entry_point": "PQ_TestRun(pdfPath) As Object",
        "return_shape": "Collection of Scripting.Dictionary with name, pass, detail",
        "case_names": [name for name in re.findall(r'activeCase = "([^"]+)"', helpers) if name != "precondition"],
        "expected_case_count": len(re.findall(r'activeCase = "([^"]+)"', helpers)) - 1,
        "requires": ["fresh disposable XLSM with no output sheet name conflicts", "VBE compile", "existing readable PDF fixture"],
        "native_execution": "NOT_RUN_BY_INSTRUMENTER",
    }
    output_root.mkdir(parents=True, exist_ok=True)
    (output_root / "manifest.json").write_text(json.dumps(manifest, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    if source_path.read_bytes() != original:
        raise RuntimeError("Product source changed during instrumentation")
    print(json.dumps({"manifest": str(output_root / "manifest.json"), "source_sha256": original_hash,
                      "diagnostic_import_sha256": manifest["diagnostic_outputs"]["import_cp932"]["sha256"]}, indent=2))


if __name__ == "__main__":
    main()
