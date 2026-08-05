from __future__ import annotations

import json
import re
from datetime import datetime
from pathlib import Path

import openpyxl


ROOT = Path(__file__).resolve().parents[1]
SOURCE = ROOT / "03_РЕЄСТР" / "Реєстр_754_3701_24.xlsx"
BACKUP_DIR = SOURCE.parent / "BACKUP"
ABSOLUTE_PATH = re.compile(r"(?<![A-Za-z0-9_])[A-Za-z]:\\[^\r\n]*")


def workbook_signature(workbook: openpyxl.Workbook) -> dict:
    signature: dict[str, object] = {"sheets": {}}
    for sheet in workbook.worksheets:
        formulas = 0
        values = 0
        for row in sheet.iter_rows():
            for cell in row:
                if cell.value is not None:
                    values += 1
                if isinstance(cell.value, str) and cell.value.startswith("="):
                    formulas += 1
        signature["sheets"][sheet.title] = {
            "dimension": sheet.calculate_dimension(),
            "tables": sorted(sheet.tables.keys()),
            "formulas": formulas,
            "nonempty_cells": values,
            "freeze": str(sheet.freeze_panes) if sheet.freeze_panes else None,
            "conditional_formats": len(sheet.conditional_formatting),
        }
    return signature


def main() -> None:
    if not SOURCE.exists():
        raise FileNotFoundError(SOURCE)

    BACKUP_DIR.mkdir(parents=True, exist_ok=True)
    timestamp = datetime.now().strftime("%Y-%m-%d_%H%M%S")
    destination = BACKUP_DIR / f"Реєстр_754_3701_24__санітизований_бекап_{timestamp}.xlsx"

    workbook = openpyxl.load_workbook(SOURCE)
    before = workbook_signature(workbook)
    sanitized: list[dict[str, str]] = []

    for sheet in workbook.worksheets:
        for row in sheet.iter_rows():
            for cell in row:
                value = cell.value
                if isinstance(value, str) and not value.startswith("=") and ABSOLUTE_PATH.search(value):
                    replacement = ABSOLUTE_PATH.sub("[LOCAL_PATH_REMOVED]", value)
                    cell.value = None if replacement == "[LOCAL_PATH_REMOVED]" else replacement
                    sanitized.append({"sheet": sheet.title, "cell": cell.coordinate})

                hyperlink = cell.hyperlink
                if hyperlink and hyperlink.target and ABSOLUTE_PATH.search(hyperlink.target):
                    cell.hyperlink = None
                    sanitized.append({"sheet": sheet.title, "cell": cell.coordinate + " (hyperlink)"})

    workbook.save(destination)
    workbook.close()

    check = openpyxl.load_workbook(destination, data_only=False, read_only=False)
    after = workbook_signature(check)
    residual: list[dict[str, str]] = []
    formula_errors: list[dict[str, str]] = []
    for sheet in check.worksheets:
        for row in sheet.iter_rows():
            for cell in row:
                value = cell.value
                if isinstance(value, str) and ABSOLUTE_PATH.search(value):
                    residual.append({"sheet": sheet.title, "cell": cell.coordinate})
                if isinstance(value, str) and value.startswith("#"):
                    formula_errors.append({"sheet": sheet.title, "cell": cell.coordinate, "value": value})
    check.close()

    structural_before = {
        sheet: {key: value for key, value in details.items() if key != "nonempty_cells"}
        for sheet, details in before["sheets"].items()
    }
    structural_after = {
        sheet: {key: value for key, value in details.items() if key != "nonempty_cells"}
        for sheet, details in after["sheets"].items()
    }
    result = {
        "source": SOURCE.name,
        "backup": destination.name,
        "backup_size": destination.stat().st_size,
        "sanitized_count": len(sanitized),
        "residual_absolute_paths": residual,
        "formula_error_literals": formula_errors,
        "structure_preserved": structural_before == structural_after,
    }
    print(json.dumps(result, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
