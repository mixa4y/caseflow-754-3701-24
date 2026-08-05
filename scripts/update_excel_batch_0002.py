from __future__ import annotations

import json
import os
import re
import shutil
import zipfile
from copy import copy
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook
from pypdf import PdfReader


ROOT = Path(__file__).resolve().parents[1]
XLSX = ROOT / "03_РЕЄСТР" / "Реєстр_754_3701_24.xlsx"
MANIFEST = ROOT / "03_РЕЄСТР" / "manifests" / "BATCH_0002_manifest.json"
BACKUP_DIR = ROOT / "03_РЕЄСТР" / "BACKUP"
TODAY = datetime(2026, 7, 19)


DOCUMENTS = [
    {
        "id": "DOC_0006",
        "number": "20260513/01",
        "document_date": datetime(2026, 5, 15),
        "incoming_date": datetime(2026, 5, 15),
        "flow": "Мій документ",
        "title": "Заява про виправлення помилок у виконавчих листах",
        "type": "Заява",
        "description": (
            "Стягувач просить виправити помилки й неповні реквізити у трьох виконавчих листах: "
            "видати один належний документ або виправити кожен із виданих."
        ),
        "expected": 13,
        "actual": 13,
        "next_action": "Перевірити ухвалу за результатом розгляду та стан виправлених виконавчих документів.",
        "notes": (
            "Основний процесуальний документ. Картка реєстрації та картка руху після реєстрації — "
            "різні технологічні файли. Картка руху підтверджує склад: 1 основний документ + 13 додатків. "
            "Історичні рішення, заяви та вкладені виконавчі листи обліковані як додатки, без нових подій."
        ),
    },
    {
        "id": "DOC_0007",
        "number": "20260527/2",
        "document_date": datetime(2026, 5, 27),
        "incoming_date": datetime(2026, 5, 28),
        "flow": "Мій документ",
        "title": "Заява про припинення повноважень представника",
        "type": "Заява",
        "description": (
            "Заявник повідомив про припинення повноважень колишнього представника та просив виключити "
            "його відомості, припинити доступ і надсилання процесуальних документів."
        ),
        "expected": 0,
        "actual": 0,
        "next_action": "Зіставити з повторною заявою DOC_0008 та результатом перевірки DOC_0009.",
        "notes": (
            "Основний процесуальний документ. Є дві різні технологічні картки: реєстраційна та картка "
            "руху після реєстрації. Картка руху містить лише основний документ, без додатків."
        ),
    },
    {
        "id": "DOC_0008",
        "number": "20260630",
        "document_date": datetime(2026, 6, 29),
        "incoming_date": datetime(2026, 6, 30),
        "flow": "Мій документ",
        "title": "Повторна заява про виключення представника та припинення доступу",
        "type": "Заява",
        "description": (
            "Повторне звернення після того, як колишній представник продовжував відображатися в ЄСІТС "
            "та залишався адресатом процесуальних документів."
        ),
        "expected": 6,
        "actual": 6,
        "next_action": "Контролювати відповідь керівника апарату та фактичне припинення доступу і доставки.",
        "notes": (
            "Основний процесуальний документ. Картка руху підтверджує склад: 1 основний документ + 6 додатків. "
            "Додаток із заявою від 27.05.2026 є повним дублікатом основного файла DOC_0007. "
            "Реєстраційна картка та картка руху після реєстрації обліковані окремо."
        ),
    },
    {
        "id": "DOC_0009",
        "number": "б/н",
        "document_date": datetime(2026, 7, 2),
        "incoming_date": datetime(2026, 7, 2),
        "flow": "Від суду",
        "title": "Супровідний лист щодо перевірки видалення представника",
        "type": "Лист",
        "description": (
            "Суддя звернулася до керівника апарату з вимогою перевірити, чому після видалення ідентифікатора "
            "колишнього представника відомості про нього продовжують відображатися в ЄСІТС."
        ),
        "expected": 0,
        "actual": 0,
        "next_action": "Отримати результат службової перевірки та підтвердження повного припинення доступу.",
        "notes": (
            "Службово-технологічний документ суду, пов’язаний із процесуальними заявами DOC_0007–DOC_0008. "
            "У пакеті є картка руху після реєстрації; окремої реєстраційної картки немає."
        ),
    },
]


EVENTS = [
    (
        "EVT_0007", datetime(2026, 5, 15), "Мій документ", "Стягувач", "Реєстрація", "DOC_0006",
        "Зареєстровано заяву про виправлення виконавчих листів, вх. 29885/26-Вх", "Опрацьовано",
        "Перевірити процесуальний результат розгляду.", None,
        "Перша картка: реєстрація вхідного документа."
    ),
    (
        "EVT_0008", datetime(2026, 5, 16, 3, 5), "Внутрішня дія", "АСДС / ЄСІТС", "Надходження документа", "DOC_0006",
        "Передано до електронного суду основний документ і 13 додатків", "Опрацьовано",
        None, None, "Друга картка: рух документа після реєстрації."
    ),
    (
        "EVT_0009", datetime(2026, 5, 28), "Мій документ", "Стягувач", "Реєстрація", "DOC_0007",
        "Зареєстровано заяву про припинення повноважень представника, вх. 32786/26-Вх", "Опрацьовано",
        "Зіставити з повторною заявою DOC_0008.", None,
        "Перша картка: реєстрація вхідного документа."
    ),
    (
        "EVT_0010", datetime(2026, 5, 28, 20, 13), "Внутрішня дія", "АСДС / ЄСІТС", "Надходження документа", "DOC_0007",
        "Передано до електронного суду заяву без додатків", "Проблема",
        "Перевірити фактичне виключення представника та припинення доступу.", None,
        "Друга картка: рух після реєстрації; подальші документи свідчать, що проблему не усунули повністю."
    ),
    (
        "EVT_0011", datetime(2026, 6, 30), "Мій документ", "Стягувач", "Реєстрація", "DOC_0008",
        "Зареєстровано повторну заяву про виключення представника, вх. 40908/26-Вх", "Опрацьовано",
        "Контролювати результат службової перевірки.", None,
        "Перша картка: реєстрація вхідного документа."
    ),
    (
        "EVT_0012", datetime(2026, 7, 2, 0, 29), "Внутрішня дія", "АСДС / ЄСІТС", "Надходження документа", "DOC_0008",
        "Передано до електронного суду основний документ і 6 додатків", "Очікує дії",
        "Отримати підтвердження припинення доступу та доставки колишньому представнику.", None,
        "Друга картка: рух документа після реєстрації."
    ),
    (
        "EVT_0013", datetime(2026, 7, 2, 18, 57), "Від суду", "Деснянський районний суд міста Києва", "Надходження документа", "DOC_0009",
        "Суддя ініціювала перевірку причин збереження відомостей представника в ЄСІТС", "Очікує дії",
        "Отримати результат перевірки керівника апарату.", None,
        "Картка руху після реєстрації; службово-технологічний документ суду."
    ),
]


def copy_row_style(ws, source_row: int, target_row: int, max_col: int) -> None:
    ws.row_dimensions[target_row].height = ws.row_dimensions[source_row].height
    for col in range(1, max_col + 1):
        source = ws.cell(source_row, col)
        target = ws.cell(target_row, col)
        if source.has_style:
            target._style = copy(source._style)
        if source.number_format:
            target.number_format = source.number_format
        target.alignment = copy(source.alignment)
        target.protection = copy(source.protection)


def integrity(path: Path, component: str) -> str:
    if component == "ПІДПИС":
        return "Потребує перевірки"
    lower = path.name.lower()
    try:
        if lower.endswith(".pdf"):
            if not PdfReader(str(path)).pages:
                return "Пошкоджений"
        elif lower.endswith(".zip"):
            with zipfile.ZipFile(path) as archive:
                if archive.testzip() is not None:
                    return "Пошкоджений"
        elif lower.endswith(".html"):
            if path.stat().st_size == 0:
                return "Пошкоджений"
        elif lower.endswith(".png"):
            if path.read_bytes()[:8] != b"\x89PNG\r\n\x1a\n":
                return "Пошкоджений"
        elif path.stat().st_size == 0:
            return "Пошкоджений"
    except Exception:
        return "Пошкоджений"
    return "Відкривається"


def last_populated_row(ws) -> int:
    for row in range(ws.max_row, 1, -1):
        if ws.cell(row, 1).value:
            return row
    return 1


def doc_formula(row: int) -> str:
    return (
        f'=IF(A{row}="","",IF(OR(F{row}="",H{row}=""),"ПЕРЕВІРИТИ",'
        f'IF(OR(M{row}="Потребує перевірки",P{row}="Потребує перевірки",Q{row}="Потребує перевірки",R{row}="Потребує перевірки"),'
        f'"ПЕРЕВІРИТИ",IF(OR(M{row}<>"Є",O{row}<N{row}),"НЕПОВНИЙ",'
        f'IF(H{row}="Від суду",IF(OR(P{row}<>"Є",Q{row}<>"Є"),"НЕПОВНИЙ","КОМПЛЕКТНИЙ"),'
        f'IF(OR(P{row}="Відсутня",Q{row}="Відсутній"),"НЕПОВНИЙ","КОМПЛЕКТНИЙ"))))))'
    )


def main() -> None:
    manifest = json.loads(MANIFEST.read_text(encoding="utf-8"))
    if manifest.get("naming_rule") != "дата_назва документа_коротко про що":
        raise ValueError("Batch files have not been renamed with the confirmed rule")
    if len(manifest["files"]) != 80:
        raise ValueError(f"Expected 80 file records, got {len(manifest['files'])}")

    wb = load_workbook(XLSX, data_only=False)
    for sheet, expected_last in [("Партії", 2), ("Документи", 6), ("Хронологія", 7), ("Файли", 25)]:
        actual = last_populated_row(wb[sheet])
        if actual != expected_last:
            raise ValueError(f"Unexpected last populated row in {sheet}: {actual}, expected {expected_last}")

    ids = {
        sheet: {wb[sheet].cell(row, 1).value for row in range(2, wb[sheet].max_row + 1) if wb[sheet].cell(row, 1).value}
        for sheet in ["Партії", "Документи", "Хронологія", "Файли"]
    }
    requested = {
        "Партії": {"BATCH_0002"},
        "Документи": {doc["id"] for doc in DOCUMENTS},
        "Хронологія": {event[0] for event in EVENTS},
        "Файли": {f"FILE_{number:04d}" for number in range(25, 105)},
    }
    for sheet, new_ids in requested.items():
        overlap = ids[sheet] & new_ids
        if overlap:
            raise ValueError(f"IDs already exist in {sheet}: {sorted(overlap)}")

    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    BACKUP_DIR.mkdir(parents=True, exist_ok=True)
    backup = BACKUP_DIR / f"Реєстр_754_3701_24__перед_оновленням_BATCH_0002__{stamp}.xlsx"
    shutil.copy2(XLSX, backup)

    ws = wb["Партії"]
    batch_values = [
        "BATCH_0002", "2/754/207/25", "Від суду", 2, TODAY, 4, 4, "Опрацьовано", TODAY,
        "4 пакети з кабінету суду. DOC_0006–DOC_0008 є заявами стягувача; DOC_0009 — лист суду. "
        "Склад кожного пакета звірено за карткою руху."
    ]
    for col, value in enumerate(batch_values, 1):
        ws.cell(3, col).value = value

    doc_dirs = {item["doc_id"]: item["doc_dir"] for item in manifest["documents"]}
    ws = wb["Документи"]
    for row, document in enumerate(DOCUMENTS, 7):
        values = [
            document["id"], None, document["number"], document["document_date"], document["incoming_date"],
            "2/754/207/25", "Деснянський районний суд міста Києва", document["flow"], document["title"],
            document["type"], document["description"], "BATCH_0002", "Є", document["expected"], document["actual"],
            "Є", "Є", "Є", doc_formula(row), document["next_action"], doc_dirs[document["id"]], None, None,
            document["notes"],
        ]
        for col, value in enumerate(values, 1):
            ws.cell(row, col).value = value

    ws = wb["Хронологія"]
    for row, event in enumerate(EVENTS, 8):
        event_id, when, direction, actor, event_type, doc_id, description, status, next_action, deadline, notes = event
        values = [
            event_id, when, "2/754/207/25", direction, actor, event_type, doc_id, description, status,
            next_action, deadline, "BATCH_0002", doc_dirs[doc_id], notes,
        ]
        for col, value in enumerate(values, 1):
            ws.cell(row, col).value = value

    ws = wb["Файли"]
    if ws.tables["FilesTable"].ref != "A1:U101":
        raise ValueError(f"Unexpected FilesTable range: {ws.tables['FilesTable'].ref}")
    ws.tables["FilesTable"].ref = "A1:U151"
    for validation in ws.data_validations.dataValidation:
        ranges = str(validation.sqref)
        validation.sqref = ranges.replace("101", "151")
    for row in range(102, 152):
        copy_row_style(ws, 101, row, 21)

    existing_hashes: dict[str, str] = {}
    for row in range(2, 26):
        file_id = ws.cell(row, 1).value
        digest = ws.cell(row, 12).value
        if file_id and digest and digest not in existing_hashes:
            existing_hashes[str(digest).upper()] = str(file_id)

    priority = {"ІНШЕ": 0, "ОСНОВНИЙ": 1, "ДОДАТОК": 2, "КАРТКА_РУХУ": 3, "ПРОТОКОЛ_КЕП": 4, "ПІДПИС": 5}
    file_records = sorted(
        manifest["files"],
        key=lambda item: (item["doc_id"], priority[item["component"]], item["normalized_name"].casefold()),
    )
    component_number: dict[str, int] = {}
    duplicate_count = 0
    for offset, record in enumerate(file_records):
        row = 26 + offset
        file_id = f"FILE_{25 + offset:04d}"
        doc_id = record["doc_id"]
        component_number[doc_id] = component_number.get(doc_id, 0) + 1
        digest = str(record["sha256"]).upper()
        duplicate_of = existing_hashes.get(digest)
        duplicate = "Так" if duplicate_of else "Ні"
        if duplicate_of:
            duplicate_count += 1
        note = record["note"]
        if duplicate_of:
            note = f"{note} Повний дублікат {duplicate_of}."
        path = Path(record["final_path"])
        values = [
            file_id, doc_id, record["component"], component_number[doc_id], record["original_name"],
            record["normalized_name"], record["relative_path"], str(path), record["extension"], record["mime"],
            record["size"], digest, duplicate, integrity(path, record["component"]), TODAY, TODAY, None, None,
            "BATCH_0002", "2/754/207/25", note,
        ]
        for col, value in enumerate(values, 1):
            ws.cell(row, col).value = value
        if digest not in existing_hashes:
            existing_hashes[digest] = file_id

    files_range_pattern = re.compile(r"((?:'Файли'|Файли)!\$?[A-Z]{1,3}\$?2:\$?[A-Z]{1,3}\$?)101")
    updated_formulas = []
    for sheet in wb.worksheets:
        for row in sheet.iter_rows():
            for cell in row:
                value = cell.value
                if isinstance(value, str) and value.startswith("=") and "Файли" in value:
                    replacement = files_range_pattern.sub(r"\g<1>151", value)
                    if replacement != value:
                        cell.value = replacement
                        updated_formulas.append(f"{sheet.title}!{cell.coordinate}")

    wb.calculation.calcMode = "auto"
    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    temp = XLSX.with_name("Реєстр_754_3701_24.__batch_0002_tmp__.xlsx")
    wb.save(temp)
    wb.close()

    check = load_workbook(temp, data_only=False)
    expected_last = {"Партії": 3, "Документи": 10, "Хронологія": 14, "Файли": 105}
    for sheet, row in expected_last.items():
        actual = last_populated_row(check[sheet])
        if actual != row:
            raise ValueError(f"Verification failed for {sheet}: {actual} != {row}")
    if check["Файли"].tables["FilesTable"].ref != "A1:U151":
        raise ValueError("FilesTable was not extended")
    formula_errors = []
    for sheet in check.worksheets:
        for row in sheet.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and cell.value.startswith("#"):
                    formula_errors.append(f"{sheet.title}!{cell.coordinate}={cell.value}")
    check.close()
    if formula_errors:
        raise ValueError("Formula error literals: " + ", ".join(formula_errors))

    os.replace(temp, XLSX)
    result = {
        "backup": backup.name,
        "documents_added": 4,
        "events_added": len(EVENTS),
        "files_added": len(file_records),
        "files_total": 104,
        "duplicate_files_in_new_batch": duplicate_count,
        "updated_formulas": updated_formulas,
    }
    print(json.dumps(result, ensure_ascii=False))


if __name__ == "__main__":
    main()
