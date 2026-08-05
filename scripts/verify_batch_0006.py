from __future__ import annotations

import hashlib
import json
from collections import Counter
from datetime import date, datetime
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils.cell import range_boundaries
from pypdf import PdfReader


ROOT = Path(__file__).resolve().parents[1]
LIVE = ROOT / "03_РЕЄСТР" / "Реєстр_754_3701_24.xlsx"
MANIFEST = ROOT / "03_РЕЄСТР" / "manifests" / "BATCH_0006_manifest.json"
EXPECTED_TABLES = {
    "Документи": ("DocumentsTable", "A1:Z70"),
    "Хронологія": ("TimelineTable", "A1:N122"),
    "Файли": ("FilesTable", "A1:U617"),
}
EXPECTED_TOTALS = {"documents": 69, "events": 121, "files": 616}


def sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest().upper()


def normalized_time(value):
    if isinstance(value, datetime):
        return value
    if isinstance(value, date):
        return datetime.combine(value, datetime.min.time())
    return datetime.max


def main() -> None:
    manifest = json.loads(MANIFEST.read_text(encoding="utf-8"))
    errors: list[str] = []
    all_items = manifest["files"] + manifest["archive_files"] + manifest["evidence"]

    for item in all_items:
        path = ROOT / item["planned_relative"]
        if not path.is_file():
            errors.append(f"missing:{item['planned_relative']}")
            continue
        if path.stat().st_size != item["size"] or sha256(path) != item["sha256"]:
            errors.append(f"hash:{item['planned_relative']}")
        if path.suffix.lower() == ".pdf":
            try:
                if not PdfReader(str(path)).pages:
                    errors.append(f"empty-pdf:{item['planned_relative']}")
            except Exception:
                errors.append(f"invalid-pdf:{item['planned_relative']}")
        if any(symbol in item["normalized_name"] for symbol in ("/", "\\", "(", ")", "'", "№")):
            errors.append(f"unsafe-name:{item['normalized_name']}")

    for item in manifest["raw_items"]:
        source = ROOT / item["source_relative"]
        target = ROOT / item["planned_relative"]
        if source.exists() or not target.exists():
            errors.append(f"raw-move:{item['source_relative']}")

    workbook = load_workbook(LIVE, data_only=False)
    try:
        docs = workbook["Документи"]
        timeline = workbook["Хронологія"]
        files = workbook["Файли"]
        for sheet_name, (name, ref) in EXPECTED_TABLES.items():
            if workbook[sheet_name].tables[name].ref != ref:
                errors.append(f"table:{sheet_name}")

        new_ids = {item["doc_id"] for item in manifest["documents"]}
        doc_max_row = range_boundaries(docs.tables["DocumentsTable"].ref)[3]
        file_max_row = range_boundaries(files.tables["FilesTable"].ref)[3]
        timeline_max_row = range_boundaries(timeline.tables["TimelineTable"].ref)[3]
        doc_rows = {docs.cell(row, 1).value: row for row in range(2, doc_max_row + 1)}
        if set(doc_rows) != {f"DOC_{number:04d}" for number in range(1, EXPECTED_TOTALS["documents"] + 1)}:
            errors.append("document-id-sequence")
        if not new_ids.issubset(doc_rows):
            errors.append("missing-document-row")

        header = {files.cell(1, col).value: col for col in range(1, files.max_column + 1)}
        main_counts = Counter()
        attachment_roles: dict[str, set[str]] = {doc_id: set() for doc_id in new_ids}
        for row in range(2, file_max_row + 1):
            doc_id = files.cell(row, header["ID документа"]).value
            component = files.cell(row, header["Компонент"]).value
            note = str(files.cell(row, header["Примітки"]).value or "")
            if doc_id in new_ids and component == "ОСНОВНИЙ":
                main_counts[doc_id] += 1
            if doc_id in new_ids and component == "ДОДАТОК":
                marker = "Роль: ДОДАТОК_"
                if marker in note:
                    role = note.split(marker, 1)[1].split(".", 1)[0]
                    attachment_roles[doc_id].add(role)
        for document in manifest["documents"]:
            doc_id = document["doc_id"]
            if main_counts[doc_id] != 1:
                errors.append(f"main-count:{doc_id}:{main_counts[doc_id]}")
            if len(attachment_roles[doc_id]) != document["actual_attachments"]:
                errors.append(f"attachment-roles:{doc_id}:{len(attachment_roles[doc_id])}")

        dates = [normalized_time(timeline.cell(row, 2).value) for row in range(2, timeline_max_row + 1) if timeline.cell(row, 2).value is not None]
        if dates != sorted(dates):
            errors.append("timeline-not-sorted")
        if len(dates) != EXPECTED_TOTALS["events"]:
            errors.append(f"event-total:{len(dates)}")

        formula_errors = []
        for sheet in workbook.worksheets:
            for row in sheet.iter_rows():
                for cell in row:
                    if isinstance(cell.value, str) and (cell.value.startswith("#") or (cell.value.startswith("=") and "#REF!" in cell.value)):
                        formula_errors.append(f"{sheet.title}!{cell.coordinate}")
        if formula_errors:
            errors.append("formula-errors:" + ",".join(formula_errors[:10]))

        if doc_max_row - 1 != EXPECTED_TOTALS["documents"]:
            errors.append(f"document-total:{doc_max_row-1}")
        if file_max_row - 1 != EXPECTED_TOTALS["files"]:
            errors.append(f"file-total:{file_max_row-1}")
    finally:
        workbook.close()

    result = {
        "status": "ok" if not errors else "failed",
        "documents_total": EXPECTED_TOTALS["documents"],
        "events_total": EXPECTED_TOTALS["events"],
        "files_total": EXPECTED_TOTALS["files"],
        "batch_documents": len(manifest["documents"]),
        "batch_attachments": sum(item["actual_attachments"] for item in manifest["documents"]),
        "batch_file_records": len(all_items),
        "generated_pdfs": sum(1 for item in manifest["files"] if item.get("generated")),
        "errors": errors,
    }
    print(json.dumps(result, ensure_ascii=False))
    if errors:
        raise SystemExit(1)


if __name__ == "__main__":
    main()
