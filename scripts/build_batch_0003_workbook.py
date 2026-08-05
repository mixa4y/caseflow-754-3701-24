from __future__ import annotations

import json
import re
from copy import copy
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.workbook.properties import CalcProperties
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import TableColumn
from pypdf import PdfReader


ROOT = Path(__file__).resolve().parents[1]
LIVE = ROOT / "03_РЕЄСТР" / "Реєстр_754_3701_24.xlsx"
PREPARED = ROOT / "tmp" / "finalize" / "BATCH_0003_PREPARED"
MANIFEST = PREPARED / "BATCH_0003_manifest_draft.json"
CATALOG = ROOT / "tmp" / "staging" / "2_754_207_25" / "BATCH_0003_FULL" / "logical_catalog.json"
OUTPUT = PREPARED / "register_pre_summaries.xlsx"
TODAY = datetime(2026, 7, 19)
PROCEEDING = "2/754/207/25"
COURT = "Деснянський районний суд міста Києва"


NEXT_ACTIONS = {
    "DOC_0010": "Зіставити з відомостями про вручення повістки.",
    "DOC_0011": "Зіставити з відомостями про вручення повістки представнику.",
    "DOC_0012": "Зіставити з результатом засідання 14.05.2024.",
    "DOC_0013": "Зіставити з відомостями про вручення відповідачу.",
    "DOC_0014": "Зіставити з відомостями про вручення представнику відповідача.",
    "DOC_0015": "Зіставити з протоколом засідання 18.06.2024.",
    "DOC_0016": "Зберігати перехресний зв’язок між 2/754/2724/24 і 2/754/207/25.",
    "DOC_0017": "Зіставити з ухвалою DOC_0018.",
    "DOC_0018": "Зберігати перехресний зв’язок між 2/754/2724/24 і 2/754/207/25.",
    "DOC_0019": "Зіставити з відомостями про вручення свідку.",
    "DOC_0020": "Зіставити з протоколом засідання 28.10.2024.",
    "DOC_0021": "Зіставити з документами засідання 13.11.2024; два архіви є дублями джерела.",
    "DOC_0022": "Зіставити з відомостями про вручення свідку.",
    "DOC_0023": "Зберігати перехресний зв’язок між 2/754/2724/24 і 2/754/207/25.",
    "DOC_0024": "Зберігати перехресний зв’язок між 2/754/2724/24 і 2/754/207/25.",
    "DOC_0025": "Контролювати виконання рішення та статус виконавчих документів.",
    "DOC_0026": "Зберігати розбіжність дат: 30.01.2025 у тексті, 31.01.2025 у картці.",
    "DOC_0027": "Зіставити з повторною заявою DOC_0028 та виданими листами DOC_0029–DOC_0031.",
    "DOC_0028": "Зіставити з виданими електронними листами DOC_0029–DOC_0031.",
    "DOC_0029": "Перевірити статус пред’явлення та виконання листа на 109 067,50 грн.",
    "DOC_0030": "Перевірити статус пред’явлення та виконання листа на 2 411,35 грн.",
    "DOC_0031": "Перевірити статус пред’явлення та виконання листа на 7 000,00 грн.",
}


EVENTS = [
    (datetime(2024, 3, 20), "Від суду", COURT, "Надходження документа", "DOC_0010", "Повістка позивачу на 14.05.2024 11:00", "Опрацьовано", "Адресат у списку кабінету не розрізняється."),
    (datetime(2024, 3, 20), "Від суду", COURT, "Надходження документа", "DOC_0011", "Повістка представнику позивача на 14.05.2024 11:00", "Опрацьовано", "Адресат у списку кабінету не розрізняється."),
    (datetime(2024, 5, 13), "Від суду", "Представник відповідача", "Реєстрація", "DOC_0012", "Зареєстровано заяву про відкладення, 21674/24-Вх", "Опрацьовано", "7 додатків; три записи мають однакові байти, але збережені як окремі позиції картки."),
    (datetime(2024, 5, 14), "Від суду", COURT, "Надходження документа", "DOC_0013", "Повістка відповідачу на 18.06.2024 10:00", "Опрацьовано", "Адресат у списку кабінету не розрізняється."),
    (datetime(2024, 5, 14), "Від суду", COURT, "Надходження документа", "DOC_0014", "Повістка представнику відповідача на 18.06.2024 10:00", "Опрацьовано", "Адресат у списку кабінету не розрізняється."),
    (datetime(2024, 5, 14), "Внутрішня дія", COURT, "Інше", "DOC_0015", "Внесено дату підготовчого засідання 18.06.2024 10:00", "Опрацьовано", "Технологічний документ."),
    (datetime(2024, 5, 14, 11, 0), "Внутрішня дія", COURT, "Судове засідання", "DOC_0016", "Протокол ВКЗ 2861253", "Опрацьовано", "У тексті 2/754/2724/24; у кабінеті 2/754/207/25."),
    (datetime(2024, 6, 14), "Від суду", "Представник відповідача", "Реєстрація", "DOC_0017", "Зареєстровано заяву про відеоконференцію, 27242/24-Вх", "Опрацьовано", "Дата самої заяви 13.06.2024."),
    (datetime(2024, 6, 14), "Від суду", COURT, "Ухвала / рішення", "DOC_0018", "Ухвала щодо участі у відеоконференції", "Опрацьовано", "У тексті 2/754/2724/24; у кабінеті 2/754/207/25."),
    (datetime(2024, 6, 20), "Від суду", COURT, "Надходження документа", "DOC_0019", "Повістка свідку на 09.09.2024 15:00", "Опрацьовано", ""),
    (datetime(2024, 9, 10), "Внутрішня дія", COURT, "Інше", "DOC_0020", "Внесено дату розгляду 28.10.2024 11:00", "Опрацьовано", "Технологічний документ."),
    (datetime(2024, 10, 28), "Внутрішня дія", COURT, "Інше", "DOC_0021", "Внесено дату розгляду 13.11.2024 14:30", "Опрацьовано", "Один логічний документ із двох ідентичних джерельних ZIP."),
    (datetime(2024, 10, 28), "Від суду", COURT, "Надходження документа", "DOC_0022", "Повістка свідку на 13.11.2024 14:30", "Опрацьовано", ""),
    (datetime(2024, 10, 28, 11, 0), "Внутрішня дія", COURT, "Судове засідання", "DOC_0023", "Протокол ВКЗ 3542861", "Опрацьовано", "У тексті 2/754/2724/24; у кабінеті 2/754/207/25."),
    (datetime(2024, 12, 17), "Внутрішня дія", COURT, "Судове засідання", "DOC_0024", "Протокол ВКЗ 3795947", "Опрацьовано", "У тексті 2/754/2724/24; у кабінеті 2/754/207/25."),
    (datetime(2025, 1, 30), "Внутрішня дія", COURT, "Судове засідання", "DOC_0026", "Протокол ВКЗ 3980957", "Опрацьовано", "Картка і метадані пакета мають дату 31.01.2025."),
    (datetime(2025, 1, 31), "Від суду", COURT, "Ухвала / рішення", "DOC_0025", "Частково задоволено позов", "Опрацьовано", "Рішення 125102170."),
    (datetime(2025, 2, 14, 20, 57), "Від суду", "АСДС / ЄСІТС", "Надходження документа", "DOC_0025", "Доставлено текст рішення до Електронного суду", "Опрацьовано", "Час за карткою руху."),
    (datetime(2025, 6, 17), "Від суду", COURT, "Набрання законної сили", "DOC_0025", "Рішення набрало законної сили", "Виконано", "Дата за карткою та виконавчими листами."),
    (datetime(2025, 8, 9, 0, 46), "Мій документ", "Стягувач", "Подання документа", "DOC_0027", "Підписано і надіслано заяву про видачу виконавчого листа", "Опрацьовано", "Перша картка — до реєстрації судом."),
    (datetime(2025, 8, 9, 1, 1), "Мій документ", "ЄСІТС", "Надходження документа", "DOC_0027", "Заяву доставлено до суду", "Опрацьовано", "Дореєстраційний етап."),
    (datetime(2025, 8, 11, 10, 10), "Мій документ", COURT, "Реєстрація", "DOC_0027", "Зареєстровано заяву, 40132/25-Вх", "Опрацьовано", "Друга картка — рух після реєстрації; 8 додатків."),
    (datetime(2026, 2, 1, 22, 37), "Мій документ", "Стягувач", "Подання документа", "DOC_0028", "Підписано і надіслано заяву про електронний виконавчий лист", "Опрацьовано", "Перша картка — до реєстрації судом."),
    (datetime(2026, 2, 1, 22, 40), "Мій документ", "ЄСІТС", "Надходження документа", "DOC_0028", "Заяву доставлено до суду", "Опрацьовано", "Дореєстраційний етап."),
    (datetime(2026, 2, 2, 11, 35), "Мій документ", COURT, "Реєстрація", "DOC_0028", "Зареєстровано заяву, 5267/26-Вх", "Опрацьовано", "Друга картка — рух після реєстрації; 5 додатків."),
    (datetime(2026, 2, 19), "Від суду", COURT, "Видача виконавчого документа", "DOC_0029", "Видано виконавчий лист на 109 067,50 грн", "Очікує дії", "Строк пред’явлення до 18.06.2028."),
    (datetime(2026, 2, 20), "Від суду", COURT, "Видача виконавчого документа", "DOC_0030", "Видано виконавчий лист на 2 411,35 грн судового збору", "Очікує дії", "Строк пред’явлення до 18.06.2028."),
    (datetime(2026, 2, 20), "Від суду", COURT, "Видача виконавчого документа", "DOC_0031", "Видано виконавчий лист на 7 000,00 грн правничої допомоги", "Очікує дії", "Строк пред’явлення до 18.06.2028."),
    (datetime(2026, 2, 21, 16, 35), "Внутрішня дія", "АСДС / ЄСІТС", "Надходження документа", "DOC_0029", "Доставлено текст виконавчого листа до Електронного суду", "Виконано", "За карткою руху."),
    (datetime(2026, 2, 21, 18, 0), "Внутрішня дія", "АСДС / ЄСІТС", "Надходження документа", "DOC_0030", "Доставлено текст виконавчого листа до Електронного суду", "Виконано", "За карткою руху."),
    (datetime(2026, 2, 21, 18, 0), "Внутрішня дія", "АСДС / ЄСІТС", "Надходження документа", "DOC_0031", "Доставлено текст виконавчого листа до Електронного суду", "Виконано", "За карткою руху."),
    (datetime(2026, 2, 22, 2, 23), "Внутрішня дія", "АСДС / ЄСІТС", "Надходження документа", "DOC_0029", "Доставлено інформацію про виконавчий лист", "Виконано", "За карткою руху."),
    (datetime(2026, 2, 22, 2, 23), "Внутрішня дія", "АСДС / ЄСІТС", "Надходження документа", "DOC_0030", "Доставлено інформацію про виконавчий лист", "Виконано", "За карткою руху."),
    (datetime(2026, 2, 22, 2, 23), "Внутрішня дія", "АСДС / ЄСІТС", "Надходження документа", "DOC_0031", "Доставлено інформацію про виконавчий лист", "Виконано", "За карткою руху."),
]


def copy_row_style(ws, source_row: int, target_row: int, max_col: int) -> None:
    ws.row_dimensions[target_row].height = ws.row_dimensions[source_row].height
    for col in range(1, max_col + 1):
        source = ws.cell(source_row, col)
        target = ws.cell(target_row, col)
        if source.has_style:
            target._style = copy(source._style)
        target.alignment = copy(source.alignment)
        target.protection = copy(source.protection)
        target.number_format = source.number_format


def last_populated_row(ws) -> int:
    for row in range(ws.max_row, 1, -1):
        if ws.cell(row, 1).value:
            return row
    return 1


def doc_formula(row: int) -> str:
    return (
        f'=IF(A{row}="","",IF(OR(F{row}="",H{row}=""),"PЕРЕВІРИТИ",'
        f'IF(OR(Z{row}="mismatch",Z{row}="cross_proceeding",Z{row}="not_verifiable"),"PЕРЕВІРИТИ",'
        f'IF(OR(M{row}="Потребує перевірки",P{row}="Потребує перевірки",Q{row}="Потребує перевірки",R{row}="Потребує перевірки"),'
        f'"PЕРЕВІРИТИ",IF(OR(M{row}<>"Є",O{row}<N{row}),"НЕПОВНИЙ",'
        f'IF(H{row}="Від суду",IF(OR(P{row}<>"Є",Q{row}<>"Є"),"НЕПОВНИЙ","КОМПЛЕКТНИЙ"),'
        f'IF(OR(P{row}="Відсутня",Q{row}="Відсутній"),"НЕПОВНИЙ","КОМПЛЕКТНИЙ")))))))'
    ).replace("PЕРЕВІРИТИ", "ПЕРЕВІРИТИ")


def add_classification_columns(wb) -> None:
    ws = wb["Документи"]
    if ws.cell(1, 25).value not in (None, "Класифікація"):
        raise ValueError("Unexpected column Y in Документи")
    if ws.cell(1, 26).value not in (None, "Статус звірки"):
        raise ValueError("Unexpected column Z in Документи")
    for col, header in [(25, "Класифікація"), (26, "Статус звірки")]:
        ws.cell(1, col)._style = copy(ws.cell(1, 24)._style)
        ws.cell(1, col).alignment = copy(ws.cell(1, 24).alignment)
        ws.cell(1, col).value = header
    ws.column_dimensions["Y"].width = 18
    ws.column_dimensions["Z"].width = 20
    table = ws.tables["DocumentsTable"]
    existing_table_names = [column.name for column in table.tableColumns]
    for column_id, name in [(25, "Класифікація"), (26, "Статус звірки")]:
        if name not in existing_table_names:
            table.tableColumns.append(TableColumn(id=column_id, name=name))
    refs = wb["Довідники"]
    refs.cell(1, 17).value = "Класифікація"
    refs.cell(2, 17).value = "Процесуальний"
    refs.cell(3, 17).value = "Технологічний"
    refs.cell(1, 18).value = "Статус звірки"
    for row, value in enumerate(["match", "mismatch", "cross_proceeding", "not_verifiable", "Не звірено"], 2):
        refs.cell(row, 18).value = value
    class_dv = DataValidation(type="list", formula1="'Довідники'!$Q$2:$Q$3", allow_blank=True)
    status_dv = DataValidation(type="list", formula1="'Довідники'!$R$2:$R$6", allow_blank=True)
    ws.add_data_validation(class_dv)
    ws.add_data_validation(status_dv)
    class_dv.add("Y2:Y200")
    status_dv.add("Z2:Z200")
    existing_class = {
        "DOC_0001": "Процесуальний", "DOC_0002": "Технологічний",
        "DOC_0003": "Процесуальний", "DOC_0004": "Технологічний",
        "DOC_0005": "Процесуальний", "DOC_0006": "Процесуальний",
        "DOC_0007": "Процесуальний", "DOC_0008": "Процесуальний", "DOC_0009": "Технологічний",
    }
    existing_status = {
        "DOC_0001": "not_verifiable", "DOC_0002": "match", "DOC_0003": "mismatch",
        "DOC_0004": "match", "DOC_0005": "match", "DOC_0006": "mismatch", "DOC_0007": "mismatch",
        "DOC_0008": "mismatch", "DOC_0009": "match",
    }
    for row in range(2, ws.max_row + 1):
        doc_id = ws.cell(row, 1).value
        if doc_id in existing_class:
            ws.cell(row, 25).value = existing_class[doc_id]
            ws.cell(row, 26).value = existing_status[doc_id]
            ws.cell(row, 19).value = doc_formula(row)


def resize_validations(ws, max_row: int) -> None:
    for validation in ws.data_validations.dataValidation:
        refs = []
        for cell_range in str(validation.sqref).split():
            refs.append(re.sub(r"(\d+)$", str(max_row), cell_range))
        validation.sqref = " ".join(refs)


def verify_physical(path: Path) -> None:
    if not path.exists() or path.stat().st_size == 0:
        raise ValueError(f"Missing or empty prepared file: {path}")
    if path.suffix.lower() == ".pdf" and not PdfReader(str(path)).pages:
        raise ValueError(f"PDF without pages: {path}")


def main() -> int:
    manifest = json.loads(MANIFEST.read_text(encoding="utf-8"))
    catalog = json.loads(CATALOG.read_text(encoding="utf-8"))
    manifest_docs = {item["doc_id"]: item for item in manifest["documents"]}
    wb = load_workbook(LIVE, data_only=False)
    add_classification_columns(wb)

    ws = wb["Партії"]
    batch_row = last_populated_row(ws) + 1
    copy_row_style(ws, 2, batch_row, 10)
    batch_values = [
        "BATCH_0003", PROCEEDING, "Від суду + Мої документи", 3, TODAY, 22, 22,
        "Опрацьовано", TODAY,
        "28 повних ZIP: 22 нові логічні документи, 3 доповнення DOC_0006–DOC_0008 і 1 дубль джерельного архіву.",
    ]
    for col, value in enumerate(batch_values, 1):
        ws.cell(batch_row, col).value = value
    ws.tables["BatchesTable"].ref = f"A1:J{batch_row}"
    resize_validations(ws, 100)

    ws = wb["Документи"]
    start_doc_row = last_populated_row(ws) + 1
    for offset, doc in enumerate(catalog["documents"]):
        row = start_doc_row + offset
        copy_row_style(ws, 2, row, 26)
        status = "Не звірено"
        notes = [f"Класифікація: {doc['classification']}."]
        if doc["doc_id"] in {"DOC_0016", "DOC_0018", "DOC_0023", "DOC_0024"}:
            notes.append("Основний текст: 2/754/2724/24; фактичне розміщення в кабінеті: 2/754/207/25.")
        if doc["doc_id"] in {"DOC_0027", "DOC_0028"}:
            notes.append("Картку подання до реєстрації, картку реєстрації вхідного документа і картку руху після реєстрації збережено окремо.")
        if doc["doc_id"] == "DOC_0021":
            notes.append("Два завантажені ZIP мають однаковий SHA-256; це один логічний документ.")
        if doc["doc_id"] == "DOC_0026":
            notes.append("У тексті протоколу — 30.01.2025; у картці і метаданих — 31.01.2025.")
        meta = manifest_docs[doc["doc_id"]]
        values = [
            doc["doc_id"], None, doc["number"] or "б/н", datetime.fromisoformat(doc["document_date"]),
            datetime.fromisoformat(doc["incoming_date"]), PROCEEDING, COURT, doc["stream"], doc["title"], doc["type"],
            None, "BATCH_0003", "Є", meta["expected_attachments"], meta["actual_attachments"], "Є", "Є", "Є",
            doc_formula(row), NEXT_ACTIONS[doc["doc_id"]], meta["planned_folder"], None, None, " ".join(notes),
            doc["classification"], status,
        ]
        for col, value in enumerate(values, 1):
            ws.cell(row, col).value = value
    doc_last = start_doc_row + len(catalog["documents"]) - 1
    ws.tables["DocumentsTable"].ref = f"A1:Z{doc_last}"
    resize_validations(ws, 200)

    for supplement in manifest["supplements"]:
        for row in range(2, doc_last + 1):
            if ws.cell(row, 1).value == supplement["doc_id"]:
                note = str(ws.cell(row, 24).value or "")
                note += " Додано окрему дореєстраційну картку подання та протокол КЕП з пакета «Мої документи»; основний файл і додатки-дублі не копійовано повторно."
                ws.cell(row, 24).value = note
                break

    ws = wb["Хронологія"]
    start_event_row = last_populated_row(ws) + 1
    start_event_number = int(str(ws.cell(start_event_row - 1, 1).value).split("_")[-1]) + 1
    doc_folders = {item["doc_id"]: item["planned_folder"] for item in manifest["documents"]}
    for offset, event in enumerate(EVENTS):
        row = start_event_row + offset
        copy_row_style(ws, 2, row, 14)
        when, direction, actor, event_type, doc_id, description, status, note = event
        values = [
            f"EVT_{start_event_number + offset:04d}", when, PROCEEDING, direction, actor, event_type, doc_id,
            description, status, NEXT_ACTIONS.get(doc_id), None, "BATCH_0003", doc_folders[doc_id], note,
        ]
        for col, value in enumerate(values, 1):
            ws.cell(row, col).value = value
    event_last = start_event_row + len(EVENTS) - 1
    ws.tables["TimelineTable"].ref = f"A1:N{event_last}"
    resize_validations(ws, 400)

    ws = wb["Файли"]
    start_file_row = last_populated_row(ws) + 1
    start_file_number = int(str(ws.cell(start_file_row - 1, 1).value).split("_")[-1]) + 1
    file_items = list(manifest["files"])
    for archive in manifest["source_archives"]:
        file_items.append(
            {
                "doc_id": archive["doc_id"], "component": "ІНШЕ", "original_name": archive["source_name"],
                "normalized_name": archive["normalized_name"], "prepared_relative": archive["prepared_relative"],
                "planned_relative": archive["planned_relative"], "extension": ".zip", "mime": "application/zip",
                "size": archive["size"], "sha256": archive["sha256"], "source_packages": [archive["package_id"]],
                "note": "Повний джерельний ZIP-пакет.",
                "duplicate_of_batch": {"package_id": archive["duplicate_of_package"]} if archive.get("duplicate_of_package") else None,
            }
        )
    for evidence in manifest["evidence"]:
        file_items.append(
            {
                "doc_id": None, "component": "ІНШЕ", "original_name": Path(evidence["source_relative"]).name,
                "normalized_name": evidence["normalized_name"], "prepared_relative": evidence["prepared_relative"],
                "planned_relative": evidence["planned_relative"], "extension": ".png", "mime": "image/png",
                "size": evidence["size"], "sha256": evidence["sha256"], "source_packages": [], "note": evidence["note"],
            }
        )
    component_count: dict[tuple[str, str], int] = {}
    existing_hash: dict[str, str] = {}
    for row in range(2, start_file_row):
        if ws.cell(row, 1).value and ws.cell(row, 12).value:
            existing_hash.setdefault(str(ws.cell(row, 12).value).upper(), str(ws.cell(row, 1).value))
    for offset, item in enumerate(file_items):
        row = start_file_row + offset
        copy_row_style(ws, 2, row, 21)
        file_id = f"FILE_{start_file_number + offset:04d}"
        key = (item.get("doc_id") or "CASE", item["component"])
        component_count[key] = component_count.get(key, 0) + 1
        prepared = ROOT / item["prepared_relative"]
        verify_physical(prepared)
        digest = str(item["sha256"]).upper()
        duplicate_ref = item.get("duplicate_of_existing_file_id") or existing_hash.get(digest)
        duplicate_batch = item.get("duplicate_of_batch")
        duplicate = "Так" if duplicate_ref or duplicate_batch else "Ні"
        notes = [item.get("note", "")]
        if item.get("role"):
            notes.append(f"Роль: {item['role']}.")
        if item.get("source_packages"):
            notes.append("Пакети: " + ", ".join(item["source_packages"]) + ".")
        if duplicate_ref:
            notes.append(f"Повний дублікат {duplicate_ref}.")
        elif duplicate_batch:
            notes.append("Повний дублікат у поточній партії: " + json.dumps(duplicate_batch, ensure_ascii=False) + ".")
        planned = ROOT / item["planned_relative"]
        values = [
            file_id, item.get("doc_id"), item["component"], component_count[key], item["original_name"], item["normalized_name"],
            item["planned_relative"], str(planned), item["extension"], item["mime"], item["size"], digest, duplicate,
            "Відкривається", TODAY, TODAY, None, None, "BATCH_0003", PROCEEDING, " ".join(filter(None, notes)),
        ]
        for col, value in enumerate(values, 1):
            ws.cell(row, col).value = value
        existing_hash.setdefault(digest, file_id)
    file_last = start_file_row + len(file_items) - 1
    ws.tables["FilesTable"].ref = f"A1:U{file_last}"
    resize_validations(ws, 1000)

    control = wb["Контроль"]
    control["B10"] = '=COUNTIF(Документи!A2:A200,"<>")'
    control["B11"] = '=COUNTIF(Файли!A2:A1000,"<>")'
    control["B12"] = '=COUNTIF(Документи!H2:H200,"Від суду")'
    control["B13"] = '=COUNTIF(Документи!H2:H200,"Мій документ")'
    control["B14"] = '=COUNTIF(Документи!S2:S200,"КОМПЛЕКТНИЙ")'
    control["B15"] = '=COUNTIF(Документи!S2:S200,"ПЕРЕВІРИТИ")'
    control["B16"] = '=COUNTIF(Документи!S2:S200,"НЕПОВНИЙ")'
    control["B17"] = '=COUNTIFS(Документи!A2:A200,"<>",Документи!P2:P200,"Відсутня")'
    control["B18"] = '=COUNTIFS(Документи!A2:A200,"<>",Документи!Q2:Q200,"Відсутній")'
    control["B19"] = '=COUNTIFS(Файли!A2:A1000,"<>",Файли!N2:N1000,"Потребує перевірки")'
    control["B20"] = '=COUNTIFS(Файли!A2:A1000,"<>",Файли!M2:M1000,"Так")'
    control["B21"] = '=COUNTIFS(Партії!A2:A100,"<>",Партії!H2:H100,"<>Опрацьовано")'
    control["B22"] = '=COUNTIF(Хронологія!A2:A400,"<>")'
    for row in range(10, 19):
        for col in range(5, 9):
            metric = "H" if col == 5 else "H" if col == 6 else "S"
            criterion = "Від суду" if col == 5 else "Мій документ" if col == 6 else "КОМПЛЕКТНИЙ" if col == 7 else "ПЕРЕВІРИТИ"
            control.cell(row, col).value = f'=COUNTIFS(Документи!F$2:F$200,D{row},Документи!{metric}$2:{metric}$200,"{criterion}")'

    proceedings = wb["Провадження"]
    for row in range(2, last_populated_row(proceedings) + 1):
        proceedings.cell(row, 7).value = f'=COUNTIFS(Документи!F$2:F$200,B{row},Документи!H$2:H$200,"Від суду")'
        proceedings.cell(row, 8).value = f'=COUNTIFS(Документи!F$2:F$200,B{row},Документи!H$2:H$200,"Мій документ")'
        proceedings.cell(row, 9).value = f'=COUNTIF(Документи!F$2:F$200,B{row})'
        proceedings.cell(row, 10).value = f'=COUNTIFS(Документи!F$2:F$200,B{row},Документи!S$2:S$200,"КОМПЛЕКТНИЙ")'
        proceedings.cell(row, 11).value = f'=COUNTIFS(Документи!F$2:F$200,B{row},Документи!S$2:S$200,"ПЕРЕВІРИТИ")'
        proceedings.cell(row, 12).value = f'=IF(COUNTIF(Документи!F$2:F$200,B{row})=0,"",MAXIFS(Документи!D$2:D$200,Документи!F$2:F$200,B{row}))'
    if wb.calculation is None:
        wb.calculation = CalcProperties()
    wb.calculation.calcMode = "auto"
    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.save(OUTPUT)
    wb.close()

    check = load_workbook(OUTPUT, data_only=False)
    expected = {
        "Партії": batch_row, "Документи": doc_last,
        "Хронологія": event_last, "Файли": file_last,
    }
    for sheet, expected_row in expected.items():
        actual = last_populated_row(check[sheet])
        if actual != expected_row:
            raise ValueError(f"{sheet}: last row {actual}, expected {expected_row}")
    if check["Документи"].tables["DocumentsTable"].ref != f"A1:Z{doc_last}":
        raise ValueError("Documents table ref mismatch")
    if check["Файли"].tables["FilesTable"].ref != f"A1:U{file_last}":
        raise ValueError("Files table ref mismatch")
    ids = [check["Документи"].cell(r, 1).value for r in range(2, doc_last + 1)]
    if len(ids) != len(set(ids)):
        raise ValueError("Duplicate DOC_ID in candidate workbook")
    check.close()
    print(json.dumps({
        "output": str(OUTPUT), "documents_added": 22, "events_added": len(EVENTS),
        "files_added": len(file_items), "document_last_row": doc_last, "file_last_row": file_last,
    }, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
