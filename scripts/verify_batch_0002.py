from __future__ import annotations

import hashlib
import json
from pathlib import Path

from openpyxl import load_workbook
from pypdf import PdfReader


ROOT = Path(__file__).resolve().parents[1]
XLSX = ROOT / "03_РЕЄСТР" / "Реєстр_754_3701_24.xlsx"
MANIFEST = ROOT / "03_РЕЄСТР" / "manifests" / "BATCH_0002_manifest.json"


def digest(path: Path) -> str:
    value = hashlib.sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            value.update(chunk)
    return value.hexdigest().upper()


def main() -> None:
    manifest = json.loads(MANIFEST.read_text(encoding="utf-8"))
    errors: list[str] = []
    names: set[str] = set()
    html_sources = 0
    converted_pdfs = 0
    for record in manifest["files"]:
        path = Path(record["final_path"])
        if not path.exists():
            errors.append(f"missing:{record['normalized_name']}")
            continue
        if digest(path) != record["sha256"]:
            errors.append(f"hash:{record['normalized_name']}")
        if not path.name[:10].count("-") == 2 or len(path.name) < 12 or path.name[10] != "_":
            errors.append(f"name_pattern:{path.name}")
        if any(char in path.name for char in ["№", "/", "\\", "(", ")", "'"]):
            errors.append(f"forbidden_char:{path.name}")
        key = str(path).casefold()
        if key in names:
            errors.append(f"duplicate_path:{path.name}")
        names.add(key)
        if path.name.lower().endswith(".html"):
            html_sources += 1
        if record.get("generated") and path.name.lower().endswith(".pdf"):
            converted_pdfs += 1
            if not PdfReader(str(path)).pages:
                errors.append(f"empty_pdf:{path.name}")

    wb = load_workbook(XLSX, data_only=False)
    expected_counts = {"Партії": 2, "Документи": 9, "Хронологія": 13, "Файли": 104}
    actual_counts = {}
    for sheet, expected in expected_counts.items():
        ws = wb[sheet]
        actual = sum(1 for row in range(2, ws.max_row + 1) if ws.cell(row, 1).value)
        actual_counts[sheet] = actual
        if actual != expected:
            errors.append(f"count:{sheet}:{actual}!={expected}")

    if wb["Файли"].tables["FilesTable"].ref != "A1:U151":
        errors.append("files_table_range")
    for row in range(7, 11):
        if not (isinstance(wb["Документи"].cell(row, 19).value, str) and wb["Документи"].cell(row, 19).value.startswith("=")):
            errors.append(f"document_formula:S{row}")
    file_ids = set()
    document_ids = {wb["Документи"].cell(row, 1).value for row in range(2, 11)}
    duplicate_rows = []
    for row in range(2, 106):
        ws = wb["Файли"]
        file_id = ws.cell(row, 1).value
        if not file_id:
            continue
        if file_id in file_ids:
            errors.append(f"duplicate_file_id:{file_id}")
        file_ids.add(file_id)
        if ws.cell(row, 2).value not in document_ids:
            errors.append(f"broken_doc_link:{file_id}")
        relative = ws.cell(row, 7).value
        full = ws.cell(row, 8).value
        if row >= 26 and (not relative or not full or not Path(full).exists()):
            errors.append(f"path_link:{file_id}")
        if ws.cell(row, 13).value == "Так" and row >= 26:
            duplicate_rows.append(file_id)

    formula_errors = []
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and cell.value.startswith("#"):
                    formula_errors.append(f"{ws.title}!{cell.coordinate}")
    wb.close()
    if formula_errors:
        errors.extend("formula_literal:" + value for value in formula_errors)
    if html_sources != 7 or converted_pdfs != 7:
        errors.append(f"html_conversion:{html_sources}/{converted_pdfs}")
    if len(duplicate_rows) != 1:
        errors.append(f"duplicates:{duplicate_rows}")

    result = {
        "ok": not errors,
        "counts": actual_counts,
        "manifest_files": len(manifest["files"]),
        "html_sources": html_sources,
        "converted_pdfs": converted_pdfs,
        "new_duplicate_rows": duplicate_rows,
        "errors": errors,
    }
    print(json.dumps(result, ensure_ascii=False, indent=2))
    if errors:
        raise SystemExit(1)


if __name__ == "__main__":
    main()
