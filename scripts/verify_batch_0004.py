from __future__ import annotations

import hashlib
import json
from collections import Counter
from datetime import date, datetime
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils.cell import range_boundaries


ROOT = Path(__file__).resolve().parents[1]
LIVE = ROOT / "03_РЕЄСТР" / "Реєстр_754_3701_24.xlsx"
MANIFEST = ROOT / "03_РЕЄСТР" / "manifests" / "BATCH_0004_manifest.json"
EXPECTED_TABLES = {
    "Документи": ("DocumentsTable", "A1:Z44"),
    "Хронологія": ("TimelineTable", "A1:N76"),
    "Файли": ("FilesTable", "A1:U454"),
}
EXPECTED_TOTALS = {"documents": 43, "events": 75, "files": 453}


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

    for item in manifest["files"] + manifest["archive_files"] + manifest["evidence"]:
        path = ROOT / item["planned_relative"]
        if not path.is_file():
            errors.append(f"missing:{item['planned_relative']}")
        elif path.stat().st_size != item["size"] or sha256(path) != item["sha256"]:
            errors.append(f"hash:{item['planned_relative']}")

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
        doc_rows = {
            docs.cell(row, 1).value: row
            for row in range(2, doc_max_row + 1)
        }
        if not new_ids.issubset(doc_rows):
            errors.append("missing-document-row")

        header = {files.cell(1, col).value: col for col in range(1, files.max_column + 1)}
        main_counts = Counter()
        attachment_counts = Counter()
        for row in range(2, file_max_row + 1):
            doc_id = files.cell(row, header["ID документа"]).value
            component = files.cell(row, header["Компонент"]).value
            if doc_id in new_ids and component == "ОСНОВНИЙ":
                main_counts[doc_id] += 1
            if doc_id in new_ids and component == "ДОДАТОК":
                attachment_counts[doc_id] += 1
        for doc in manifest["documents"]:
            doc_id = doc["doc_id"]
            if main_counts[doc_id] != 1:
                errors.append(f"main-count:{doc_id}:{main_counts[doc_id]}")
            if attachment_counts[doc_id] != doc["actual_attachments"]:
                errors.append(f"attachment-count:{doc_id}:{attachment_counts[doc_id]}")

        dates = []
        for row in range(2, timeline_max_row + 1):
            value = timeline.cell(row, 2).value
            if value is not None:
                dates.append(normalized_time(value))
        if dates != sorted(dates):
            errors.append("timeline-not-sorted")

        formula_errors = []
        for sheet in workbook.worksheets:
            for row in sheet.iter_rows():
                for cell in row:
                    if isinstance(cell.value, str) and cell.value.startswith("#"):
                        formula_errors.append(f"{sheet.title}!{cell.coordinate}")
        if formula_errors:
            errors.append("formula-errors:" + ",".join(formula_errors[:10]))
    finally:
        workbook.close()

    result = {
        "status": "ok" if not errors else "failed",
        "documents_total": EXPECTED_TOTALS["documents"],
        "events_total": EXPECTED_TOTALS["events"],
        "files_total": EXPECTED_TOTALS["files"],
        "batch_documents": len(manifest["documents"]),
        "batch_attachments": sum(item["actual_attachments"] for item in manifest["documents"]),
        "batch_file_records": len(manifest["files"]) + len(manifest["archive_files"]) + len(manifest["evidence"]),
        "errors": errors,
    }
    print(json.dumps(result, ensure_ascii=False))
    if errors:
        raise SystemExit(1)


if __name__ == "__main__":
    main()
