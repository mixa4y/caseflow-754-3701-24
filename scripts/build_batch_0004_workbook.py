from __future__ import annotations

import copy
import json
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.formula.translate import Translator
from openpyxl.workbook.properties import CalcProperties


ROOT = Path(__file__).resolve().parents[1]
LIVE = ROOT / "03_РЕЄСТР" / "Реєстр_754_3701_24.xlsx"
PREPARED = ROOT / "tmp" / "finalize" / "BATCH_0004_PREPARED"
MANIFEST = PREPARED / "BATCH_0004_manifest_draft.json"
OUTPUT = PREPARED / "register_candidate.xlsx"
TODAY = datetime(2026, 7, 21)
PROCEEDING = "6/754/253/25"
COURT = "Деснянський районний суд міста Києва"


EVENTS = [
    ("2025-07-28T00:00:00", "Від суду", "Довгий Б.С.", "Реєстрація", "DOC_0033", "Зареєстровано заяву боржника про відстрочку виконання рішення, 37689/25-Вх", "Опрацьовано", None, "Основний PDF сканований; предмет підтверджує реєстраційна картка."),
    ("2025-08-13T13:48:39", "Внутрішня дія", COURT, "Реєстрація", "DOC_0039", "Справу передано раніше визначеному складу суду — судді Бабко В.В.", "Опрацьовано", None, "Технологічний документ, який підтверджує автоматизований розподіл."),
    ("2025-08-14T01:07:00", "Мій документ", "Стягувач", "Подання документа", "DOC_0042", "Підписано клопотання про дистанційне ознайомлення з матеріалами", "Опрацьовано", None, "Дореєстраційна картка руху."),
    ("2025-08-14T01:19:00", "Мій документ", "ЄСІТС", "Надходження документа", "DOC_0042", "Клопотання доставлено до суду", "Опрацьовано", None, "Дореєстраційна картка руху."),
    ("2025-08-14T11:13:00", "Мій документ", COURT, "Реєстрація", "DOC_0042", "Клопотання зареєстровано, 40938/25-Вх", "Опрацьовано", None, "Шість додатків."),
    ("2025-08-14T00:00:00", "Внутрішня дія", COURT, "Інше", "DOC_0041", "Внесено дату слухання 02.09.2025 о 09:45, зал № 20", "Опрацьовано", None, "Технологічний документ."),
    ("2025-09-02T09:38:00", "Мій документ", "Стягувач", "Подання документа", "DOC_0038", "Підписано і надіслано заперечення проти відстрочки", "Опрацьовано", None, "Дореєстраційна картка руху."),
    ("2025-09-02T09:53:00", "Мій документ", COURT, "Реєстрація", "DOC_0038", "Заперечення зареєстровано, 44070/25-Вх", "Опрацьовано", None, "Вісім додатків."),
    ("2025-09-02T09:45:00", "Мій документ", "Стягувач", "Подання документа", "DOC_0036", "Підписано заяву про уточнення банківських реквізитів", "Опрацьовано", None, "Дореєстраційна картка руху."),
    ("2025-09-02T09:50:00", "Мій документ", "ЄСІТС", "Надходження документа", "DOC_0036", "Заяву про реквізити доставлено до суду", "Опрацьовано", None, "Дореєстраційна картка руху."),
    ("2025-09-02T10:14:00", "Мій документ", COURT, "Реєстрація", "DOC_0036", "Заяву про реквізити зареєстровано, 44085/25-Вх", "Потребує перевірки", None, "Чотири додатки; один банківський PDF технічно пошкоджений."),
    ("2025-09-11T00:00:00", "Внутрішня дія", COURT, "Інше", "DOC_0037", "Внесено дату слухання 21.10.2025 о 15:00, зал № 20", "Опрацьовано", None, "Технологічний документ."),
    ("2025-09-11T10:13:00", "Мій документ", "Стягувач", "Подання документа", "DOC_0040", "Підписано і надіслано додаткові пояснення щодо відстрочки", "Опрацьовано", None, "Дореєстраційна картка руху."),
    ("2025-09-11T10:14:00", "Мій документ", "ЄСІТС", "Надходження документа", "DOC_0040", "Додаткові пояснення доставлено до суду", "Опрацьовано", None, "Дореєстраційна картка руху."),
    ("2025-09-11T11:35:00", "Мій документ", COURT, "Реєстрація", "DOC_0040", "Додаткові пояснення зареєстровано, 46032/25-Вх", "Опрацьовано", None, "Один додаток — проєкт договору про порядок виплат."),
    ("2025-09-12T03:05:00", "Мій документ", "Стягувач", "Подання документа", "DOC_0032", "Підписано клопотання про видачу електронного виконавчого листа", "Опрацьовано", None, "Дореєстраційна картка руху."),
    ("2025-09-12T03:07:00", "Мій документ", "ЄСІТС", "Надходження документа", "DOC_0032", "Клопотання доставлено до суду", "Опрацьовано", None, "Дореєстраційна картка руху."),
    ("2025-09-12T09:06:00", "Мій документ", COURT, "Реєстрація", "DOC_0032", "Клопотання зареєстровано, 46237/25-Вх", "Опрацьовано", None, "П’ять додатків; дореєстраційна і післяреєстраційна картки збережені окремо."),
    ("2025-10-21T00:00:00", "Від суду", COURT, "Ухвала / рішення", "DOC_0034", "Задоволено заяву боржника; виконання рішення відстрочено до 31.01.2026", "Виконано", None, "Строк виконання визначено з 01.02.2026."),
    ("2025-10-23T14:45:00", "Від суду", "АСДС / ЄСІТС", "Надходження документа", "DOC_0034", "Текст ухвали доставлено до Електронного суду", "Виконано", None, "За карткою руху судового документа."),
    ("2026-01-29T00:00:00", "Від суду", COURT, "Набрання законної сили", "DOC_0034", "Ухвала про відстрочку набрала законної сили", "Виконано", None, "За довідкою ДНЗС і карткою руху."),
    ("2026-02-01T00:00:00", "Внутрішня дія", COURT, "Початок строку", "DOC_0034", "Розпочався визначений ухвалою строк виконання рішення", "Виконано", None, "Відстрочка діяла до 31.01.2026."),
    ("2026-02-17T00:00:00", "Мій документ", "Третя особа за заявника", "Виконання", "DOC_0043", "Сплачено 484,48 грн судового збору до видачі виконавчого листа", "Потребує перевірки", None, "Факт і призначення платежу наведено в заяві та квитанції; рахунок має інший код бюджетної класифікації."),
    ("2026-02-25T00:00:00", "Від суду", COURT, "Видача виконавчого документа", "DOC_0035", "Видано виконавчий лист про стягнення 484,48 грн судового збору", "Потребує перевірки", "2026-04-30T00:00:00", "Строк пред’явлення до 30.04.2026."),
    ("2026-02-26T23:42:00", "Мій документ", "Стягувач", "Надсилання стороні", "DOC_0043", "Заяву та додатки доставлено Державній судовій адміністрації України", "Опрацьовано", None, "За дореєстраційною карткою і квитанцією доставки."),
    ("2026-02-26T23:44:00", "Мій документ", "Стягувач", "Подання документа", "DOC_0043", "Заяву надіслано до суду", "Опрацьовано", None, "Первинне провадження в документі — 6/754/253/25."),
    ("2026-02-26T23:55:00", "Мій документ", "ЄСІТС", "Надходження документа", "DOC_0043", "Заяву доставлено до суду", "Опрацьовано", None, "Дореєстраційний етап."),
    ("2026-03-03T09:35:00", "Мій документ", COURT, "Реєстрація", "DOC_0043", "Заяву зареєстровано, 11373/26-Вх", "Потребує перевірки", None, "Суд фактично створив провадження 6/754/166/26; первинним залишається 6/754/253/25."),
]


def rel(path: Path) -> str:
    return str(path.relative_to(ROOT)).replace("/", "\\")


def last_populated_row(ws) -> int:
    for row in range(ws.max_row, 1, -1):
        if ws.cell(row, 1).value not in (None, ""):
            return row
    return 1


def max_numeric_id(ws, prefix: str) -> int:
    values = []
    for row in range(2, ws.max_row + 1):
        value = str(ws.cell(row, 1).value or "")
        if value.startswith(prefix):
            values.append(int(value.split("_")[-1]))
    return max(values, default=0)


def copy_row_style(ws, source_row: int, target_row: int, max_col: int) -> None:
    ws.row_dimensions[target_row].height = ws.row_dimensions[source_row].height
    for col in range(1, max_col + 1):
        source = ws.cell(source_row, col)
        target = ws.cell(target_row, col)
        target._style = copy.copy(source._style)
        target.alignment = copy.copy(source.alignment)
        target.protection = copy.copy(source.protection)
        target.number_format = source.number_format


def document_formula(ws, row: int) -> str:
    source_formula = ws.cell(2, 19).value
    translated = Translator(source_formula, origin="S2").translate_formula(f"S{row}")
    return f'=IF(COUNTIFS(Файли!$B$2:$B$1000,A{row},Файли!$N$2:$N$1000,"Потребує перевірки")>0,"ПЕРЕВІРИТИ",{translated[1:]})'


def snapshot_row(ws, row: int, max_col: int) -> dict:
    return {
        "original_row": row,
        "height": ws.row_dimensions[row].height,
        "cells": [
            {
                "value": ws.cell(row, col).value,
                "style": copy.copy(ws.cell(row, col)._style),
                "alignment": copy.copy(ws.cell(row, col).alignment),
                "protection": copy.copy(ws.cell(row, col).protection),
                "number_format": ws.cell(row, col).number_format,
                "hyperlink": copy.copy(ws.cell(row, col).hyperlink),
                "comment": copy.copy(ws.cell(row, col).comment),
            }
            for col in range(1, max_col + 1)
        ],
    }


def restore_row(ws, row: int, record: dict) -> None:
    ws.row_dimensions[row].height = record["height"]
    for col, state in enumerate(record["cells"], start=1):
        cell = ws.cell(row, col)
        cell.value = state["value"]
        cell._style = copy.copy(state["style"])
        cell.alignment = copy.copy(state["alignment"])
        cell.protection = copy.copy(state["protection"])
        cell.number_format = state["number_format"]
        cell._hyperlink = copy.copy(state["hyperlink"])
        cell.comment = copy.copy(state["comment"])


def sort_timeline(ws) -> None:
    rows = [row for row in range(2, ws.max_row + 1) if ws.cell(row, 1).value]
    records = [snapshot_row(ws, row, 14) for row in rows]
    records.sort(key=lambda item: (item["cells"][1]["value"] or datetime.max, item["original_row"]))
    for row, record in zip(rows, records):
        restore_row(ws, row, record)


def main() -> int:
    manifest = json.loads(MANIFEST.read_text(encoding="utf-8"))
    if manifest.get("batch_id") != "BATCH_0004" or len(manifest.get("documents", [])) != 12:
        raise ValueError("Неправильний або неповний маніфест BATCH_0004")
    wb = load_workbook(LIVE, data_only=False)

    batches = wb["Партії"]
    batch_row = last_populated_row(batches) + 1
    copy_row_style(batches, 2, batch_row, 10)
    batch_values = [
        "BATCH_0004", PROCEEDING, "Від суду + Мої документи", 4, TODAY, 12, 12, "Опрацьовано", TODAY,
        "16 джерельних пакетів: 12 логічних документів, 33 додатки та окремі технологічні файли. Один PDF-додаток потребує ручної перевірки. Провадження змішані лише у спільній хронології; первинні зв’язки збережено.",
    ]
    for col, value in enumerate(batch_values, 1):
        batches.cell(batch_row, col).value = value
    batches.tables["BatchesTable"].ref = f"A1:J{batch_row}"

    docs = wb["Документи"]
    start_doc = last_populated_row(docs) + 1
    if start_doc != 33:
        raise ValueError(f"Очікував перший новий рядок документів 33, отримано {start_doc}")
    for offset, item in enumerate(manifest["documents"]):
        row = start_doc + offset
        copy_row_style(docs, 2, row, 26)
        notes = [
            f"Основний документ відокремлено від {item['actual_attachments']} додатків.",
            "Картки руху, реєстраційна картка, КЕП і підписи обліковані як технологічні файли цього комплекту.",
            f"Статус звірки: {item['verification']}.",
        ]
        if item["doc_id"] == "DOC_0036":
            notes.append("Додаток «20250901_Закриття_ рахунку.pdf» технічно пошкоджений; збережений без змін і потребує ручної перевірки.")
        if item["doc_id"] == "DOC_0042":
            notes.append("У тексті клопотання РНОКПП заявника не збігається з реквізитами в шапці; дані не виправлялись.")
        if item["doc_id"] == "DOC_0043":
            notes.append("Primary proceeding: 6/754/253/25; cabinet proceeding: 6/754/166/26.")
        values = [
            item["doc_id"], None, item["number"], datetime.fromisoformat(item["date"]),
            datetime.fromisoformat(item["incoming"]), PROCEEDING, COURT, item["flow"], item["title"], item["type"],
            item["summary"], "BATCH_0004", "Є", item["expected_attachments"], item["actual_attachments"],
            "Є", "Є", "Є", None, item["next_action"], item["planned_folder"], None, None,
            " ".join(notes), item["classification"], item["verification"],
        ]
        for col, value in enumerate(values, 1):
            docs.cell(row, col).value = value
        docs.cell(row, 19).value = document_formula(docs, row)
    doc_last = start_doc + len(manifest["documents"]) - 1
    docs.tables["DocumentsTable"].ref = f"A1:Z{doc_last}"

    timeline = wb["Хронологія"]
    start_event = last_populated_row(timeline) + 1
    next_event_id = max_numeric_id(timeline, "EVT_") + 1
    doc_folder = {item["doc_id"]: item["planned_folder"] for item in manifest["documents"]}
    next_action = {item["doc_id"]: item["next_action"] for item in manifest["documents"]}
    for offset, event in enumerate(EVENTS):
        row = start_event + offset
        copy_row_style(timeline, 2, row, 14)
        when, direction, actor, event_type, doc_id, description, status, deadline, note = event
        values = [
            f"EVT_{next_event_id + offset:04d}", datetime.fromisoformat(when), PROCEEDING, direction, actor,
            event_type, doc_id, description, status, next_action[doc_id],
            datetime.fromisoformat(deadline) if deadline else None, "BATCH_0004", doc_folder[doc_id], note,
        ]
        for col, value in enumerate(values, 1):
            timeline.cell(row, col).value = value
    event_last = start_event + len(EVENTS) - 1
    timeline.tables["TimelineTable"].ref = f"A1:N{event_last}"
    sort_timeline(timeline)

    files_ws = wb["Файли"]
    start_file = last_populated_row(files_ws) + 1
    next_file_id = max_numeric_id(files_ws, "FILE_") + 1
    raw_source_by_planned = {item["planned_relative"]: item["source_relative"] for item in manifest["raw_items"] if item["kind"] == "file"}
    file_items = []
    for item in manifest["files"]:
        file_items.append({**item, "physical_relative": item["prepared_relative"]})
    for item in manifest["archive_files"]:
        file_items.append({**item, "physical_relative": raw_source_by_planned[item["planned_relative"]]})
    for item in manifest["evidence"]:
        file_items.append({**item, "physical_relative": item["prepared_relative"]})

    existing_hash = {}
    for row in range(2, start_file):
        if files_ws.cell(row, 1).value and files_ws.cell(row, 12).value:
            existing_hash.setdefault(str(files_ws.cell(row, 12).value).upper(), str(files_ws.cell(row, 1).value))
    batch_hash = {}
    component_counts = {}
    for offset, item in enumerate(file_items):
        row = start_file + offset
        copy_row_style(files_ws, 2, row, 21)
        physical = ROOT / item["physical_relative"]
        if not physical.is_file() or physical.stat().st_size != item["size"]:
            raise ValueError(f"Відсутній або змінений підготовлений файл: {item['physical_relative']}")
        digest = str(item["sha256"]).upper()
        duplicate_ref = existing_hash.get(digest) or batch_hash.get(digest)
        doc_key = item.get("doc_id") or "CASE"
        key = (doc_key, item["component"])
        component_counts[key] = component_counts.get(key, 0) + 1
        notes = [item.get("note", ""), f"Роль: {item.get('role', '')}."]
        if duplicate_ref:
            notes.append(f"Повний дублікат {duplicate_ref}.")
        if item.get("duplicate_source_names"):
            notes.append("Джерельні назви основного документа: " + "; ".join(item["duplicate_source_names"]) + ".")
        planned = ROOT / item["planned_relative"]
        values = [
            f"FILE_{next_file_id + offset:04d}", item.get("doc_id"), item["component"], component_counts[key],
            item["original_name"], item["normalized_name"], item["planned_relative"], str(planned), item["extension"],
            item["mime"], item["size"], digest, "Так" if duplicate_ref else "Ні", item.get("open_status", "Відкривається"),
            TODAY, TODAY, None, None, "BATCH_0004", PROCEEDING, " ".join(filter(None, notes)),
        ]
        for col, value in enumerate(values, 1):
            files_ws.cell(row, col).value = value
        existing_hash.setdefault(digest, values[0])
        batch_hash.setdefault(digest, values[0])
    file_last = start_file + len(file_items) - 1
    files_ws.tables["FilesTable"].ref = f"A1:U{file_last}"

    proceedings = wb["Провадження"]
    for row in range(2, proceedings.max_row + 1):
        if proceedings.cell(row, 2).value == PROCEEDING:
            proceedings.cell(row, 4).value = COURT
            proceedings.cell(row, 5).value = "Опрацьовано"
            proceedings.cell(row, 6).value = "Від суду + Мої документи"
            note = str(proceedings.cell(row, 13).value or "")
            proceedings.cell(row, 13).value = note + " BATCH_0004: 12 логічних документів; один пошкоджений PDF-додаток потребує перевірки. Основний документ і додатки розділені."
            break

    if wb.calculation is None:
        wb.calculation = CalcProperties()
    wb.calculation.calcMode = "auto"
    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.save(OUTPUT)
    wb.close()

    check = load_workbook(OUTPUT, read_only=False, data_only=False)
    ids = [check["Документи"].cell(row, 1).value for row in range(2, doc_last + 1) if check["Документи"].cell(row, 1).value]
    event_dates = [check["Хронологія"].cell(row, 2).value for row in range(2, event_last + 1) if check["Хронологія"].cell(row, 1).value]
    if len(ids) != len(set(ids)) or set(f"DOC_{n:04d}" for n in range(1, 44)) != set(ids):
        raise ValueError("Порушено покриття або унікальність DOC_ID")
    if event_dates != sorted(event_dates):
        raise ValueError("Хронологія після побудови не відсортована")
    if check["Файли"].tables["FilesTable"].ref != f"A1:U{file_last}":
        raise ValueError("Неправильний діапазон FilesTable")
    check.close()
    print(json.dumps({
        "output": rel(OUTPUT), "documents_added": len(manifest["documents"]), "events_added": len(EVENTS),
        "files_added": len(file_items), "document_last_row": doc_last, "event_last_row": event_last,
        "file_last_row": file_last,
    }, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
