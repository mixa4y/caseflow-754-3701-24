from __future__ import annotations

import importlib.util
import json
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.workbook.properties import CalcProperties


ROOT = Path(__file__).resolve().parents[1]
LIVE = ROOT / "03_РЕЄСТР" / "Реєстр_754_3701_24.xlsx"
PREPARED = ROOT / "tmp" / "finalize" / "BATCH_0008_PREPARED"
MANIFEST = PREPARED / "BATCH_0008_manifest_draft.json"
OUTPUT = PREPARED / "register_candidate.xlsx"
PROCEEDING = "6/754/150/26"
COURT = "Деснянський районний суд міста Києва"
TODAY = datetime(2026, 7, 22)


EVENTS = [
    ("2026-02-25T00:00:00", PROCEEDING, "Від суду", COURT, "Реєстрація", "DOC_0070", "Заяву боржника про розстрочку зареєстровано за вхідним 10011/26-Вх", "Опрацьовано", None, "Післяреєстраційна картка у провадженні 6/754/150/26."),
    ("2026-02-25T13:07:22", PROCEEDING, "Внутрішня дія", COURT, "Передача раніше визначеному складу", "DOC_0077", "Матеріали про розстрочку передано судді Бабко В.В.", "Виконано", None, "Автоматизований протокол."),
    ("2026-02-26T10:23:00", PROCEEDING, "Від суду", "АСДС / ЄСІТС", "Надходження документа", "DOC_0077", "Протокол передачі доставлено до Електронного суду", "Виконано", None, "Картка руху судового документа."),
    ("2026-03-19T00:00:00", PROCEEDING, "Від суду", COURT, "Ухвала / рішення", "DOC_0078", "Заяву боржника задоволено частково: 12 платежів по 9 873,24 грн до 25 числа", "Потребує контролю", None, "Загальна сума 118 478,85 грн."),
    ("2026-03-20T15:20:00", PROCEEDING, "Внутрішня дія", COURT, "Створення електронного файла", "DOC_0078", "Електронний файл ухвали підготовлено в АСДС", "Виконано", None, "Картка руху судового документа."),
    ("2026-03-20T15:27:00", PROCEEDING, "Від суду", "АСДС / ЄСІТС", "Надходження документа", "DOC_0078", "Інформацію про ухвалу передано до Електронного суду", "Виконано", None, "Післяреєстраційний етап."),
    ("2026-03-20T15:52:00", PROCEEDING, "Від суду", "Електронний суд", "Доставка документа", "DOC_0078", "Ухвалу доставлено до електронного кабінету стягувача", "Виконано", None, "Час із картки руху документа."),
    ("2026-03-26T09:05:00", PROCEEDING, "Мій документ", "Стягувач", "Підписання КЕП", "DOC_0079", "Підписано заяву про надання матеріалів для ознайомлення", "Опрацьовано", None, "Дореєстраційна картка користувача."),
    ("2026-03-26T09:06:00", PROCEEDING, "Мій документ", "Стягувач", "Подання документа", "DOC_0079", "Заяву надіслано до суду через Електронний суд", "Опрацьовано", None, "Додатків у картці немає."),
    ("2026-03-26T09:15:00", PROCEEDING, "Мій документ", "ЄСІТС", "Надходження документа", "DOC_0079", "Заяву доставлено до Деснянського районного суду", "Опрацьовано", None, "Дореєстраційний етап."),
    ("2026-03-26T10:24:00", PROCEEDING, "Мій документ", COURT, "Реєстрація", "DOC_0079", "Заяву зареєстровано за вхідним 16887/26-Вх", "Опрацьовано", None, "Початок післяреєстраційного етапу."),
    ("2026-03-27T07:00:00", PROCEEDING, "Внутрішня дія", COURT, "Створення електронного файла", "DOC_0079", "Сформовано судову післяреєстраційну картку заяви", "Виконано", None, "Основний документ у картці показано як вкладення, але окремим додатком він не є."),
    ("2026-03-28T01:44:00", PROCEEDING, "Внутрішня дія", COURT, "Зміна стану", "DOC_0079", "Картка заяви набула післяреєстраційного стану в АСДС", "Опрацьовано", None, "Зіставлено дві різні картки руху одного документа."),
    ("2026-05-28T08:21:00", PROCEEDING, "Внутрішня дія", COURT, "Поява післяреєстраційної картки", "DOC_0076", "У провадженні 6/754/150/26 доступна післяреєстраційна картка DOC_0076 з тим самим основним файлом і чотирма додатками", "Опрацьовано", None, "Файли тотожні вже облікованому комплекту; новими є картка та її підпис."),
    ("2026-06-10T20:42:00", PROCEEDING, "Внутрішня дія", COURT, "Пізня поява документа", "DOC_0070", "Післяреєстраційна картка заяви боржника стала доступною в Електронному суді", "Потребує перевірки", None, "Реєстраційна дата картки — 25.02.2026; видимість/передача інформації — 10.06.2026."),
]


def helpers():
    spec = importlib.util.spec_from_file_location("batch4_builder", ROOT / "scripts" / "build_batch_0004_workbook.py")
    module = importlib.util.module_from_spec(spec)
    assert spec.loader is not None
    spec.loader.exec_module(module)
    return module


def main() -> None:
    h = helpers()
    manifest = json.loads(MANIFEST.read_text(encoding="utf-8"))
    if manifest.get("batch_id") != "BATCH_0008" or len(manifest.get("documents", [])) != 3:
        raise RuntimeError("Неповний маніфест BATCH_0008")
    wb = load_workbook(LIVE, data_only=False)

    batches = wb["Партії"]
    row = h.last_populated_row(batches) + 1
    h.copy_row_style(batches, 2, row, 10)
    values = ["BATCH_0008", PROCEEDING, "Від суду + Мої документи", 8, TODAY, 3, 3, "Опрацьовано", TODAY,
              "3 нові логічні документи; 0 додатків; додано післяреєстраційні картки DOC_0070, DOC_0076 і DOC_0079 без дублювання основних документів."]
    for col, value in enumerate(values, 1):
        batches.cell(row, col).value = value
    batches.tables["BatchesTable"].ref = f"A1:J{row}"

    docs = wb["Документи"]
    start_doc = h.last_populated_row(docs) + 1
    if start_doc != 78:
        raise RuntimeError(f"Очікував рядок 78, отримано {start_doc}")
    for offset, item in enumerate(manifest["documents"]):
        row = start_doc + offset
        h.copy_row_style(docs, 2, row, 26)
        notes = f"Основний документ відокремлено від {item['actual_attachments']} додатків. Статус звірки: {item['verification']}."
        if item["doc_id"] == "DOC_0079":
            notes += " Збережено окремі картки до та після реєстрації; основний документ у судовій картці не рахується додатком."
        vals = [
            item["doc_id"], None, item["number"], datetime.fromisoformat(item["date"]), datetime.fromisoformat(item["incoming"]),
            item["primary_proceeding"], COURT, item["flow"], item["title"], item["type"], item["summary"], "BATCH_0008", "Є",
            item["expected_attachments"], item["actual_attachments"], "Є", "Є", "Є", None, item["next_action"], item["planned_folder"],
            None, None, notes, item["classification"], item["verification"],
        ]
        for col, value in enumerate(vals, 1):
            docs.cell(row, col).value = value
        docs.cell(row, 19).value = h.document_formula(docs, row)
    doc_last = start_doc + 2
    docs.tables["DocumentsTable"].ref = f"A1:Z{doc_last}"

    doc_rows = {docs.cell(r, 1).value: r for r in range(2, doc_last + 1)}
    row70 = doc_rows["DOC_0070"]
    docs.cell(row70, 6).value = PROCEEDING
    docs.cell(row70, 3).value = "10011/26-Вх"
    docs.cell(row70, 26).value = "match"
    docs.cell(row70, 20).value = "Контролювати виконання графіка за ухвалою DOC_0078 та зберігати окремо факт попередньої появи файла у пакеті DOC_0043."
    docs.cell(row70, 24).value = (str(docs.cell(row70, 24).value or "") +
        " Належна післяреєстраційна картка встановлює провадження 6/754/150/26 і вхідний 10011/26-Вх. Історично тотожний файл був також підкладений до пакета DOC_0043 у 6/754/166/26; пізня видимість картки — 10.06.2026.")

    row76 = doc_rows["DOC_0076"]
    docs.cell(row76, 24).value = (str(docs.cell(row76, 24).value or "") +
        " У первинному провадженні 6/754/150/26 знайдено належну післяреєстраційну картку з тим самим основним файлом і 4 додатками; історичне відображення у 6/754/166/26 збережено як cross_proceeding.")

    timeline = wb["Хронологія"]
    start_event = h.last_populated_row(timeline) + 1
    next_event = h.max_numeric_id(timeline, "EVT_") + 1
    folders = {item["doc_id"]: item["planned_folder"] for item in manifest["documents"]}
    actions = {item["doc_id"]: item["next_action"] for item in manifest["documents"]}
    for doc_id in ("DOC_0070", "DOC_0076"):
        r = doc_rows[doc_id]
        folders[doc_id] = docs.cell(r, 21).value
        actions[doc_id] = docs.cell(r, 20).value
    for offset, event in enumerate(EVENTS):
        row = start_event + offset
        h.copy_row_style(timeline, 2, row, 14)
        when, proceeding, direction, actor, event_type, doc_id, description, status, deadline, note = event
        vals = [f"EVT_{next_event + offset:04d}", datetime.fromisoformat(when), proceeding, direction, actor, event_type, doc_id, description,
                status, actions[doc_id], deadline, "BATCH_0008", folders[doc_id], note]
        for col, value in enumerate(vals, 1):
            timeline.cell(row, col).value = value
    event_last = start_event + len(EVENTS) - 1
    timeline.tables["TimelineTable"].ref = f"A1:N{event_last}"
    h.sort_timeline(timeline)

    files_ws = wb["Файли"]
    start_file = h.last_populated_row(files_ws) + 1
    next_file = h.max_numeric_id(files_ws, "FILE_") + 1
    raw_source = {(item["planned_relative"], item["sha256"]): item["source_relative"] for item in manifest["raw_items"] if item["kind"] == "file"}
    items = [{**item, "physical_relative": item["prepared_relative"]} for item in manifest["files"]]
    items += [{**item, "physical_relative": raw_source[(item["planned_relative"], item["sha256"])]} for item in manifest["archive_files"]]
    items += [{**item, "physical_relative": item["prepared_relative"]} for item in manifest["evidence"]]
    existing_hash = {}
    for r in range(2, start_file):
        if files_ws.cell(r, 1).value and files_ws.cell(r, 12).value:
            existing_hash.setdefault(str(files_ws.cell(r, 12).value).upper(), str(files_ws.cell(r, 1).value))
    component_counts = {}
    for offset, item in enumerate(items):
        row = start_file + offset
        h.copy_row_style(files_ws, 2, row, 21)
        physical = ROOT / item["physical_relative"]
        if not physical.is_file() or physical.stat().st_size != item["size"]:
            raise RuntimeError(f"Відсутній підготовлений файл: {item['normalized_name']}")
        digest = str(item["sha256"]).upper()
        duplicate = existing_hash.get(digest)
        key = (item.get("doc_id") or "CASE", item["component"])
        component_counts[key] = component_counts.get(key, 0) + 1
        notes = [item.get("note", ""), f"Роль: {item.get('role', '')}."]
        if duplicate:
            notes.append(f"Повний дублікат {duplicate}.")
        vals = [
            f"FILE_{next_file + offset:04d}", item.get("doc_id"), item["component"], component_counts[key], item["original_name"], item["normalized_name"],
            item["planned_relative"], str(ROOT / item["planned_relative"]), item["extension"], item["mime"], item["size"], digest,
            "Так" if duplicate else "Ні", item.get("open_status", "Відкривається"), TODAY, TODAY, None, None, "BATCH_0008", PROCEEDING,
            " ".join(filter(None, notes)),
        ]
        for col, value in enumerate(vals, 1):
            files_ws.cell(row, col).value = value
        existing_hash.setdefault(digest, vals[0])
    file_last = start_file + len(items) - 1
    files_ws.tables["FilesTable"].ref = f"A1:U{file_last}"

    proceedings = wb["Провадження"]
    target_row = None
    for r in range(2, proceedings.max_row + 1):
        if proceedings.cell(r, 2).value == PROCEEDING:
            target_row = r
            break
    if target_row is None:
        target_row = h.last_populated_row(proceedings) + 1
        h.copy_row_style(proceedings, 2, target_row, 13)
        proceedings.cell(target_row, 1).value = f"PR_{target_row - 1:03d}"
        proceedings.cell(target_row, 2).value = PROCEEDING
        proceedings.cell(target_row, 3).value = "754/3701/24"
    proceedings.cell(target_row, 4).value = COURT
    proceedings.cell(target_row, 5).value = "Опрацьовано"
    proceedings.cell(target_row, 6).value = "Від суду + Мої документи"
    proceedings.cell(target_row, 13).value = "BATCH_0008: 3 нові документи; післяреєстраційні картки DOC_0070, DOC_0076 і DOC_0079; зафіксовано пізню появу картки DOC_0070."
    proceedings.tables["ProceedingsTable"].ref = f"A1:M{h.last_populated_row(proceedings)}"

    if wb.calculation is None:
        wb.calculation = CalcProperties()
    wb.calculation.calcMode = "auto"
    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.save(OUTPUT)
    wb.close()

    check = load_workbook(OUTPUT, data_only=False)
    ids = [check["Документи"].cell(r, 1).value for r in range(2, doc_last + 1)]
    dates = [check["Хронологія"].cell(r, 2).value for r in range(2, check["Хронологія"].max_row + 1) if check["Хронологія"].cell(r, 1).value]
    if set(ids) != {f"DOC_{n:04d}" for n in range(1, 80)} or dates != sorted(dates):
        raise RuntimeError("Контроль DOC_ID або хронології не пройдено")
    check.close()
    print(json.dumps({
        "documents_added": 3,
        "events_added": len(EVENTS),
        "files_added": len(items),
        "document_last_row": doc_last,
        "event_last_row": event_last,
        "file_last_row": file_last,
    }, ensure_ascii=False))


if __name__ == "__main__":
    main()
