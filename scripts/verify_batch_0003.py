from __future__ import annotations

import hashlib
import json
from collections import Counter
from pathlib import Path

from openpyxl import load_workbook
from pypdf import PdfReader


ROOT = Path(__file__).resolve().parents[1]
MANIFEST = ROOT / "03_РЕЄСТР" / "manifests" / "BATCH_0003_manifest.json"
WORKBOOK = ROOT / "03_РЕЄСТР" / "Реєстр_754_3701_24.xlsx"


def sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest().upper()


def main() -> int:
    manifest = json.loads(MANIFEST.read_text(encoding="utf-8"))
    checked_files = 0
    bad: list[str] = []
    for item in manifest["files"]:
        path = ROOT / item["planned_relative"]
        if not path.exists() or sha256(path) != item["sha256"]:
            bad.append(item["planned_relative"])
            continue
        if path.suffix.lower() == ".pdf" and not PdfReader(str(path)).pages:
            bad.append(item["planned_relative"] + " [no pages]")
            continue
        checked_files += 1
    for item in manifest["source_archives"]:
        path = ROOT / item["planned_relative"]
        if not path.exists() or sha256(path) != item["sha256"]:
            bad.append(item["planned_relative"])
        else:
            checked_files += 1
    for item in manifest["evidence"]:
        path = ROOT / item["planned_relative"]
        if not path.exists() or sha256(path) != item["sha256"]:
            bad.append(item["planned_relative"])
        else:
            checked_files += 1
    if bad:
        raise ValueError("Physical file verification failed: " + ", ".join(bad[:20]))

    wb = load_workbook(WORKBOOK, data_only=False)
    docs = wb["Документи"]
    doc_rows = [row for row in range(2, docs.max_row + 1) if docs.cell(row, 1).value]
    doc_ids = [str(docs.cell(row, 1).value) for row in doc_rows]
    if doc_ids != [f"DOC_{number:04d}" for number in range(1, 32)]:
        raise ValueError("DOC_ID sequence mismatch")
    if docs.tables["DocumentsTable"].ref != "A1:Z32":
        raise ValueError("DocumentsTable range mismatch")
    files = wb["Файли"]
    file_ids = [files.cell(row, 1).value for row in range(2, files.max_row + 1) if files.cell(row, 1).value]
    if len(file_ids) != 310 or len(file_ids) != len(set(file_ids)):
        raise ValueError("File ID count/uniqueness mismatch")
    if files.tables["FilesTable"].ref != "A1:U311":
        raise ValueError("FilesTable range mismatch")
    events = wb["Хронологія"]
    event_ids = [events.cell(row, 1).value for row in range(2, events.max_row + 1) if events.cell(row, 1).value]
    if len(event_ids) != 47 or len(event_ids) != len(set(event_ids)):
        raise ValueError("Event ID count/uniqueness mismatch")
    formula_literals = []
    for sheet in wb.worksheets:
        for row in sheet.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and cell.value.startswith("#"):
                    formula_literals.append(f"{sheet.title}!{cell.coordinate}={cell.value}")
    status_counter = Counter(str(docs.cell(row, 26).value) for row in doc_rows)
    class_counter = Counter(str(docs.cell(row, 25).value) for row in doc_rows)
    empty_summaries = [docs.cell(row, 1).value for row in doc_rows if not docs.cell(row, 11).value]
    wb.close()
    if formula_literals:
        raise ValueError("Formula error literals: " + ", ".join(formula_literals[:20]))
    if empty_summaries:
        raise ValueError(f"Empty summaries: {empty_summaries}")

    remaining_inbox = [
        str(path.relative_to(ROOT))
        for path in (ROOT / "00_INBOX" / "2_754_207_25").rglob("*")
        if path.is_file()
    ]
    if remaining_inbox:
        raise ValueError(f"Processed inbox still contains files: {remaining_inbox}")

    print(
        json.dumps(
            {
                "physical_files_verified": checked_files,
                "logical_documents_total": len(doc_ids),
                "file_rows_total": len(file_ids),
                "timeline_events_total": len(event_ids),
                "verification_statuses": dict(status_counter),
                "classifications": dict(class_counter),
                "remaining_inbox_files": len(remaining_inbox),
            },
            ensure_ascii=False,
        )
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
